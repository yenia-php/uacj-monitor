# -*- coding: utf-8 -*-
"""
UACJ Monitor v10 (local)
=======================
Revisa el portal de inscripciones y toma el mejor grupo disponible segun
la lista de prioridad de cada materia (ver config.ini).

Reglas:
  - Si la materia NO esta en tu proyecto -> la AGREGA al primer grupo libre
    de la lista (el de mayor prioridad que tenga lugar).
  - Si YA esta en tu proyecto -> solo CAMBIA a un grupo MEJOR que el actual.
    Nunca te baja a uno de menor prioridad.
  - Despues de guardar, relee el proyecto y confirma que el grupo nuevo
    aparece. Solo si lo confirma avisa "CONFIRMADO".
  - Al conseguir el grupo ideal (el primero de la lista), esa materia se
    apaga sola y ya no se vuelve a buscar.
  - Aviso: archivo .txt en el Escritorio que se abre en el Bloc de notas.
"""

import sys
import os
import re
import gc
import json
import time
import configparser
import traceback
from datetime import datetime
from urllib.parse import urljoin

# Prioridad de CPU baja: no compite con tus programas.
if sys.platform == 'win32':
    try:
        import ctypes
        ctypes.windll.kernel32.SetPriorityClass(
            ctypes.windll.kernel32.GetCurrentProcess(), 0x00004000)  # BELOW_NORMAL
    except Exception:
        pass

import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
from bs4 import BeautifulSoup

try:
    import lxml  # noqa: F401
    BS_PARSER = os.environ.get('UACJ_PARSER', 'lxml')
except ImportError:
    BS_PARSER = 'html.parser'

# --------------------------------------------------------------------------
#  RUTAS
# --------------------------------------------------------------------------
SCRIPT_DIR     = os.environ.get('UACJ_HOME') or os.path.dirname(os.path.abspath(__file__))
CONFIG_FILE    = os.environ.get('UACJ_CONFIG') or os.path.join(SCRIPT_DIR, 'config.ini')
ESTADO_FILE    = os.environ.get('UACJ_ESTADO') or os.path.join(SCRIPT_DIR, 'estado.json')
NOMBRE         = os.environ.get('UACJ_NOMBRE', '').strip()      # etiqueta de la usuaria (varias cuentas)
TODOS_ESTADOS  = [x.strip() for x in os.environ.get('UACJ_TODOS_ESTADOS', '').split(',') if x.strip()]
LOG_DIR        = os.path.join(SCRIPT_DIR, 'logs')
LOCK_FILE      = os.path.join(SCRIPT_DIR, '_monitor' + ('_' + re.sub(r'\W', '', NOMBRE) if NOMBRE else '') + '.lock')
HEARTBEAT_FILE = os.path.join(SCRIPT_DIR, 'ultimo_chequeo.txt')
LOCK_MAX_AGE   = 5 * 60
MAX_LOGS       = 300

# Materias que se monitorean: (id en config.ini, nombre para mostrar, clave por defecto)
MATERIAS = [
    ('CALCULO3', 'CALCULO III', 'CBE-9930-24'),
    ('FISICA',   'FISICA PARA LA INGENIERIA I', 'CBE-9925-24'),
]

# Controles ASP.NET del portal (verificados en el HTML real)
T_GRID     = '_ctl0$ContentPlaceHolder1$gvMatyGpos'     # tabla del proyecto: Select$N
T_MENU_PRY = '_ctl0$ContentPlaceHolder1$mnuMatyGpos'    # C=Cambiar M=Materias G=Guardar
T_MENU_MAT = '_ctl0$ContentPlaceHolder1$mnuMaterias'    # S=Grupos
T_MENU_GRP = '_ctl0$ContentPlaceHolder1$mnuGrupos'      # C=Cambiar grupo  A=Agregar a proyecto
T_PPAL     = '_ctl0$mnuPpal'                            # P=Proyecto  S=Cerrar sesion


class PortalError(Exception):
    pass


class CredencialesInvalidas(PortalError):
    pass


# --------------------------------------------------------------------------
#  UTILIDADES
# --------------------------------------------------------------------------
def ahora():
    tz = os.environ.get('UACJ_TZ')
    if tz:
        try:
            from zoneinfo import ZoneInfo
            return datetime.now(ZoneInfo(tz)).replace(tzinfo=None)
        except Exception:
            pass
    return datetime.now()


def _norm(s):
    """Minusculas, sin acentos ni puntos (para comparar textos del portal)."""
    s = (s or '').lower().replace('.', '')
    for a, b in zip('áéíóúüñ', 'aeiouun'):
        s = s.replace(a, b)
    return ' '.join(s.split())


def carpeta_escritorio():
    """Escritorio real del usuario (incluye Escritorio redirigido a OneDrive)."""
    candidatos = []
    if sys.platform == 'win32':
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                                r'Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders') as k:
                valor, _ = winreg.QueryValueEx(k, 'Desktop')
                candidatos.append(os.path.expandvars(valor))
        except Exception:
            pass
    home = os.path.expanduser('~')
    for sub in ('Desktop', 'Escritorio',
                os.path.join('OneDrive', 'Desktop'), os.path.join('OneDrive', 'Escritorio')):
        candidatos.append(os.path.join(home, sub))
    for c in candidatos:
        if c and os.path.isdir(c):
            return c
    return SCRIPT_DIR


# --------------------------------------------------------------------------
#  CONFIG Y ESTADO
# --------------------------------------------------------------------------
def _leer_texto(ruta):
    with open(ruta, 'rb') as f:
        raw = f.read()
    for enc in ('utf-8-sig', 'cp1252'):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode('latin-1')


def parse_grupos(valor):
    """'Y:ESPINOSA, W:LOPEZ, O' -> [('Y','espinosa'), ('W','lopez'), ('O','')]"""
    out = []
    for item in (valor or '').split(','):
        item = item.strip()
        if not item:
            continue
        letra, _, doc = item.partition(':')
        out.append((letra.strip().upper(), _norm(doc)))
    return out


def cargar_config():
    if not os.path.exists(CONFIG_FILE):
        raise PortalError(f"No encuentro config.ini en {CONFIG_FILE}")
    cp = configparser.ConfigParser(interpolation=None)   # None: la clave puede llevar %
    cp.read_string(_leer_texto(CONFIG_FILE))
    if 'CONFIGURACION' not in cp:
        raise PortalError("config.ini no tiene la seccion [CONFIGURACION].")
    c = cp['CONFIGURACION']
    clave = (os.environ.get('UACJ_CLAVE') or c.get('CLAVE', '')).strip()
    if clave in ('', 'PON_TU_CONTRASENA_AQUI'):
        raise PortalError("Falta escribir tu CLAVE (contrasena) en config.ini.")
    # Lista de materias: MATERIAS_IDS = CALCULO3, FISICA  (si no existe, las de siempre)
    por_defecto = {m_id: (nom, cl) for m_id, nom, cl in MATERIAS}
    ids = [x.strip().upper() for x in c.get('MATERIAS_IDS', '').split(',') if x.strip()] or [m_id for m_id, _, _ in MATERIAS]
    materias = []
    for mid in ids:
        nom_def, clave_def = por_defecto.get(mid, (mid, ''))
        clave_mat = c.get(f'{mid}_CLAVE', clave_def).strip().upper()
        if not clave_mat:
            raise PortalError(f"Falta {mid}_CLAVE en {os.path.basename(CONFIG_FILE)}.")
        materias.append({
            'id': mid,
            'nombre': c.get(f'{mid}_NOMBRE', nom_def).strip(),
            'activa': c.getboolean(f'MONITOREAR_{mid}', True),
            'clave': clave_mat,
            'grupos': parse_grupos(c.get(f'{mid}_GRUPOS_PRIORIDAD', '')),
            'empalma': [x.strip().upper() for x in c.get(f'{mid}_EMPALMA_CON', '').split(',') if x.strip()],
        })
    return {
        'base_url': c.get('BASE_URL', 'https://escolar.uacj.mx/Inscripciones').strip().rstrip('/'),
        'usuario': (os.environ.get('UACJ_USUARIO') or c.get('USUARIO', '')).strip(),
        'clave': clave,
        'materias': materias,
    }


def mtime_config():
    if os.environ.get('UACJ_CLAVE'):        # nube: firma estable segun usuario+clave
        import hashlib
        h = hashlib.sha256((os.environ.get('UACJ_USUARIO', '') + os.environ['UACJ_CLAVE']).encode()).hexdigest()
        return float(int(h[:8], 16))
    try:
        return os.path.getmtime(CONFIG_FILE)
    except OSError:
        return 0


def cargar_estado():
    try:
        with open(ESTADO_FILE, encoding='utf-8') as f:
            data = json.load(f)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def guardar_estado(estado):
    tmp = ESTADO_FILE + '.tmp'
    try:
        with open(tmp, 'w', encoding='utf-8') as f:
            json.dump(estado, f, indent=2, ensure_ascii=False)
        os.replace(tmp, ESTADO_FILE)      # escritura atomica: nunca queda a medias
    except Exception:
        pass


# --------------------------------------------------------------------------
#  HTTP
# --------------------------------------------------------------------------
def crear_sesion():
    s = requests.Session()
    # Solo se reintentan GET. Un POST (cambio de grupo) NUNCA se repite solo.
    retry = Retry(total=2, backoff_factor=1, status_forcelist=[500, 502, 503, 504],
                  allowed_methods=['GET'], raise_on_status=False)
    ad = HTTPAdapter(pool_connections=1, pool_maxsize=1, max_retries=retry)
    s.mount('https://', ad)
    s.mount('http://', ad)
    s.headers.update({
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)',
        'Accept-Language': 'es-MX,es;q=0.9',
    })
    return s


def req(sesion, metodo, url, **kw):
    kw.setdefault('timeout', 20)
    try:
        r = sesion.request(metodo, url, **kw)
        r.raise_for_status()
        return r
    except requests.exceptions.Timeout:
        raise PortalError(f"El portal no respondio a tiempo ({url})")
    except requests.exceptions.ConnectionError:
        raise PortalError(f"Sin conexion con el portal ({url}). Revisa tu internet.")
    except requests.exceptions.HTTPError as e:
        raise PortalError(f"El portal respondio con error: {e}")


# --------------------------------------------------------------------------
#  ASP.NET / PARSEO
# --------------------------------------------------------------------------
def parse(html):
    return BeautifulSoup(html, BS_PARSER)


def campos(soup):
    return {t['name']: t.get('value', '')
            for t in soup.find_all('input', attrs={'type': 'hidden'}) if t.get('name')}


def postback(soup, target, arg, extra=None):
    p = campos(soup)
    p['__EVENTTARGET'] = target
    p['__EVENTARGUMENT'] = arg
    if extra:
        p.update(extra)
    return p


def mapa_cols(tabla):
    tr = tabla.find('tr')
    if not tr:
        return {}
    return {_norm(th.get_text(strip=True)): i
            for i, th in enumerate(tr.find_all('th', recursive=False))}


def col(cells, mapa, nombre, default=''):
    idx = mapa.get(_norm(nombre))
    if idx is not None and idx < len(cells):
        return cells[idx].get_text(' ', strip=True)
    return default


def _num(v):
    try:
        return int(re.sub(r'\D', '', v) or 0)
    except ValueError:
        return 0


def fila_grupo(row, mapa):
    """Una fila de la tabla de grupos. Solo celdas hijas directas (hay subtablas)."""
    cells = row.find_all('td', recursive=False)
    if len(cells) < 5:
        return None
    grupo = col(cells, mapa, 'grupo')
    if not grupo:
        return None
    chk = row.find('input', attrs={'type': 'checkbox', 'name': re.compile(r'chkGpo')})

    horario = ''
    idx = mapa.get('horario')
    if idx is not None and idx < len(cells):
        sub = cells[idx].find_all('td')
        horario = (' / '.join(t.get_text(strip=True) for t in sub)
                   if sub else cells[idx].get_text(' ', strip=True))

    return {
        'grupo': grupo.strip(),
        'docente': col(cells, mapa, 'docente'),
        'ubicacion': col(cells, mapa, 'ubicacion'),
        'horario': horario,
        'cupo': _num(col(cells, mapa, 'cupo')),
        'preinscritos': _num(col(cells, mapa, 'preinscritos')),
        'inscritos': _num(col(cells, mapa, 'inscritos')),
        # La casilla habilitada ES la senal del portal de que hay lugar
        # (las filas en rojo vienen con la casilla bloqueada).
        'disponible': bool(chk and not chk.get('disabled')),
        'chk_name': chk['name'] if chk else None,
    }


def leer_grupos(tabla):
    mapa = mapa_cols(tabla)
    grupos = {}
    for row in tabla.find_all('tr', recursive=False)[1:]:
        info = fila_grupo(row, mapa)
        if info:
            grupos[info['grupo'].upper()] = info
    return grupos


def leer_proyecto(soup):
    """
    Devuelve {clave: {'idx','grupo','docente','msg'}} si la pagina es la del
    Proyecto de Inscripcion (aunque este vacio), o None si es otra pagina.
    """
    tabla = soup.find('table', id=lambda x: x and 'gvMatyGpos' in str(x))
    es_proyecto = tabla is not None or soup.find('a', href=re.compile('mnuMatyGpos')) is not None
    if not es_proyecto:
        return None
    res = {}
    if tabla is None:
        return res
    mapa = mapa_cols(tabla)
    for i, row in enumerate(tabla.find_all('tr', recursive=False)[1:]):
        cells = row.find_all('td', recursive=False)
        clave = col(cells, mapa, 'clave').strip().upper()
        if not clave:
            continue
        res[clave] = {
            'idx': i,
            'grupo': col(cells, mapa, 'grupo').strip(),
            'docente': col(cells, mapa, 'docente'),
            'msg': ' '.join(x for x in (col(cells, mapa, 'mensaje inf materia'),
                                        col(cells, mapa, 'mensaje inf grupo')) if x),
        }
    return res


# --------------------------------------------------------------------------
#  PORTAL
# --------------------------------------------------------------------------
class Portal:
    def __init__(self, base_url, sesion=None):
        self.base = base_url.rstrip('/')
        self._inyectada = sesion is not None
        self.s = sesion or crear_sesion()
        self.cred = None

    def enviar(self, soup, target, arg, extra=None):
        """Postback ASP.NET al action del formulario de la pagina actual."""
        form = soup.find('form')
        action = form.get('action') if form else None
        url = urljoin(self.base + '/', action) if action else self.base + '/'
        r = req(self.s, 'POST', url, data=postback(soup, target, arg, extra))
        return parse(r.text)

    def sesion_fresca(self):
        """Portal nuevo (sesion y cookies nuevas) para comprobar lo realmente guardado."""
        p = Portal(self.base, self.s if self._inyectada else None)
        return p

    def login(self, usuario, clave):
        self.cred = (usuario, clave)
        r = req(self.s, 'GET', self.base + '/')
        datos = campos(parse(r.text))
        datos.update({'txtUsuario': usuario, 'txtClave': clave,
                      'btnEntrar.x': '1', 'btnEntrar.y': '1'})
        r2 = req(self.s, 'POST', self.base + '/', data=datos)
        soup = parse(r2.text)
        if leer_proyecto(soup) is not None:
            return soup
        if soup.find('input', attrs={'name': 'txtClave'}):
            raise CredencialesInvalidas("El portal rechazo el usuario o la contrasena.")
        raise PortalError("Respuesta inesperada del portal despues del login.")

    def a_proyecto(self, soup):
        """Asegura estar en la pantalla del Proyecto (sin usar GET directo)."""
        if leer_proyecto(soup) is not None:
            return soup
        soup2 = self.enviar(soup, T_PPAL, 'P')
        if leer_proyecto(soup2) is None:
            raise PortalError("No pude volver a la pantalla del Proyecto.")
        return soup2

    def logout(self, soup):
        try:
            self.enviar(soup, T_PPAL, 'S')
        except Exception:
            pass


# --------------------------------------------------------------------------
#  LOGICA POR MATERIA
# --------------------------------------------------------------------------
def elegir(grupos, candidatos):
    """
    Recorre los candidatos EN ORDEN DE PRIORIDAD y devuelve el primero que
    tenga lugar y cuyo docente coincida con el esperado (si se indico).
    """
    lineas = []
    for letra, doc_esperado in candidatos:
        g = grupos.get(letra)
        if g is None:
            lineas.append(f"Grupo {letra}: no aparece en la oferta")
            continue
        datos = f"cupo {g['cupo']}, preinscritos {g['preinscritos']}, inscritos {g['inscritos']}"
        if doc_esperado and doc_esperado not in _norm(g['docente']):
            lineas.append(f"Grupo {letra}: el docente es '{g['docente']}', no el esperado "
                          f"('{doc_esperado}'). Lo ignoro por seguridad")
            continue
        if g['disponible']:
            lineas.append(f"Grupo {letra} ({g['docente']}): CON LUGAR ({datos})")
            return g, lineas
        lineas.append(f"Grupo {letra}: bloqueado, sin lugar ({datos})")
    return None, lineas


def buscar_para_cambio(portal, soup_proy, actual, candidatos):
    soup_sel = portal.enviar(soup_proy, T_GRID, f"Select${actual['idx']}")
    soup_cb = portal.enviar(soup_sel, T_MENU_PRY, 'C')
    tabla = soup_cb.find('table', id=lambda x: x and 'gvOfertaAcademica' in str(x))
    if tabla is None:
        raise PortalError("No cargo la lista de grupos para cambio de grupo.")
    elegido, lineas = elegir(leer_grupos(tabla), candidatos)
    return elegido, lineas, soup_cb


def _fila_materia(soup, clave):
    """Fila de la oferta de materias cuya columna Clave es `clave` -> (casilla o None) | 'NO'."""
    for tr in soup.find_all('tr'):
        celdas = [c.get_text(strip=True).upper() for c in tr.find_all('td', recursive=False)]
        if clave in celdas:
            chk = tr.find('input', attrs={'type': 'checkbox', 'name': re.compile('chkMateria')})
            return chk if chk is not None else 'SIN_CASILLA'
    return 'NO'


def _enlace_grupos(soup):
    """Destino real del enlace 'Grupos (...)' del menu de materias (por si cambia entre pestanas)."""
    for a in soup.find_all('a', href=re.compile('mnuMaterias')):
        if a.get_text(strip=True).lower().startswith('grupos'):
            m_ = re.search(r"__doPostBack\('([^']+)','([^']*)'\)", a.get('href', ''))
            if m_:
                return m_.group(1), m_.group(2)
    return T_MENU_MAT, 'S'


def buscar_para_alta(portal, soup_proy, clave, candidatos):
    soup_mat = portal.enviar(soup_proy, T_MENU_PRY, 'M')
    if soup_mat.find('table', id=lambda x: x and 'gvOfertaMaterias' in str(x)) is None:
        raise PortalError("No cargo la Oferta de Materias.")

    lineas, soup_hit, chk = [], None, None
    soup_act = soup_mat
    for pestana, nombre in (('O', 'Obligatorias'), ('P', 'Optativas'), ('N', 'No viables')):
        if pestana != 'O':
            try:
                soup_act = portal.enviar(soup_act, T_MENU_MAT, pestana)
            except PortalError as e:
                lineas.append(f"{nombre}: no pude abrir la pestana ({e})")
                continue
        fila = _fila_materia(soup_act, clave)
        if fila == 'NO':
            continue
        if fila == 'SIN_CASILLA' or fila.get('disabled'):
            lineas.append(f"{clave} aparece en {nombre} pero su casilla esta bloqueada (aun no puedes inscribirla)")
            return None, lineas, None
        soup_hit, chk = soup_act, fila
        lineas.append(f"{clave} encontrada en {nombre}")
        break
    if soup_hit is None:
        return None, lineas + [f"{clave} no aparece en Obligatorias, Optativas ni No viables "
                               f"(aun no se abre o no esta disponible para ti)"], None

    destino, arg = _enlace_grupos(soup_hit)
    soup_gr = portal.enviar(soup_hit, destino, arg, {chk['name']: 'on'})
    tabla_g = soup_gr.find('table', id=lambda x: x and 'gvOfertaAcademica' in str(x))
    if tabla_g is None:
        raise PortalError("No cargo la lista de grupos de la materia.")
    grupos = leer_grupos(tabla_g)
    cands = candidatos or [(letra, '') for letra in grupos]      # sin lista = el primero libre
    elegido, l2 = elegir(grupos, cands)
    return elegido, lineas + l2, soup_gr


def guardar_y_verificar(portal, soup_tras_accion, clave, letra, log):
    """Guarda cambios y confirma con una SESION NUEVA que el grupo quedo guardado."""
    soup_p = portal.a_proyecto(soup_tras_accion)
    borrador = (leer_proyecto(soup_p) or {}).get(clave)
    log(f"  Borrador del proyecto: {('Grupo ' + borrador['grupo']) if borrador else 'la materia no aparece'}")
    soup_g = portal.enviar(soup_p, T_MENU_PRY, 'G')            # Guardar cambios
    soup_fin = portal.a_proyecto(soup_g)
    fila = (leer_proyecto(soup_fin) or {}).get(clave)
    ok = bool(fila and fila['grupo'].strip().upper() == letra.upper())
    # Comprobacion independiente: sesion nueva, login nuevo, lectura desde cero
    if ok and portal.cred:
        try:
            p2 = portal.sesion_fresca()
            soup2 = p2.login(*portal.cred)
            fila2 = (leer_proyecto(soup2) or {}).get(clave)
            p2.logout(soup2)
            if fila2 and fila2['grupo'].strip().upper() == letra.upper():
                log(f"  Reconfirmado con sesion nueva: Grupo {fila2['grupo']}")
            else:
                log(f"  ATENCION: con sesion nueva el portal muestra "
                    f"{('Grupo ' + fila2['grupo']) if fila2 else 'que la materia no esta'}: el cambio NO quedo guardado")
                ok, fila = False, fila2
        except Exception as e:
            log(f"  (No pude reconfirmar con sesion nueva: {e}. Revisa el portal.)")
    return ok, fila, soup_fin


def procesar_materia(portal, mat, soup_proy, log):
    clave, prio = mat['clave'], mat['grupos']
    letras = [l for l, _ in prio]
    res = {'id': mat['id'], 'nombre': mat['nombre'], 'estado': 'SIN_LUGAR',
           'detalle': [], 'cambio': None, 'soup': None, 'completo': False}

    proyecto = leer_proyecto(soup_proy) or {}
    actual = proyecto.get(clave)

    if actual:
        g_act = actual['grupo'].strip().upper()
        if not prio:
            res.update(estado='COMPLETO', completo=True,
                       detalle=[f"Ya esta en tu proyecto (Grupo {g_act})"])
            return res
        if g_act == letras[0]:
            res.update(estado='COMPLETO', completo=True,
                       detalle=[f"Ya estas en el grupo ideal (Grupo {g_act} - {actual['docente']})"])
            return res
        # Solo grupos MEJORES que el actual (nunca bajar de prioridad)
        candidatos = prio[:letras.index(g_act)] if g_act in letras else prio
        res['detalle'].append(f"Actual: Grupo {g_act} - {actual['docente']}")
        res['detalle'].append("Busco mejorar a: " + ' > '.join(l for l, _ in candidatos))
        modo = 'cambio'
        elegido, lineas, soup_ctx = buscar_para_cambio(portal, soup_proy, actual, candidatos)
        g_antes, d_antes = g_act, actual['docente']
    else:
        res['detalle'].append("Aun no esta en tu proyecto")
        modo = 'alta'
        elegido, lineas, soup_ctx = buscar_para_alta(portal, soup_proy, clave, prio)
        g_antes, d_antes = 'No inscrita', '-'

    res['detalle'] += lineas
    if not elegido:
        return res

    # ---- Hay lugar: aplicar ----
    evento = 'C' if modo == 'cambio' else 'A'
    log(f"  >>> {mat['nombre']}: tomando Grupo {elegido['grupo']} ({'cambio' if modo == 'cambio' else 'alta'})")
    soup_post = portal.enviar(soup_ctx, T_MENU_GRP, evento, {elegido['chk_name']: 'on'})
    ok, fila, soup_fin = guardar_y_verificar(portal, soup_post, clave, elegido['grupo'], log)
    res['soup'] = soup_fin
    res['cambio'] = {
        'materia': mat['nombre'], 'clave': clave,
        'accion': 'CAMBIO DE GRUPO' if modo == 'cambio' else 'MATERIA AGREGADA',
        'antes': f"Grupo {g_antes} - {d_antes}",
        'ahora': f"Grupo {elegido['grupo']} - {elegido['docente']}",
        'horario': elegido['horario'], 'ubicacion': elegido['ubicacion'],
        'confirmado': ok,
        'nota': '' if ok else (f"El proyecto muestra: {('Grupo ' + fila['grupo']) if fila else 'la materia no aparece'}. "
                               f"{fila['msg'] if fila else ''}").strip(),
    }
    if ok:
        res['estado'] = 'CAMBIO_OK'
        res['detalle'].append(f"CONFIRMADO en el portal: Grupo {elegido['grupo']}")
        if not prio or elegido['grupo'].upper() == letras[0]:
            res['completo'] = True
            res['detalle'].append("Es el grupo ideal: este monitor se apaga.")
    else:
        res['estado'] = 'NO_CONFIRMADO'
        res['detalle'].append("NO se pudo confirmar en el portal. " + res['cambio']['nota'])
    return res


# --------------------------------------------------------------------------
#  AVISOS Y REGISTROS
# --------------------------------------------------------------------------

# --------------------------------------------------------------------------
#  CANAL DE REGISTRO (Discord, sin notificaciones)
# --------------------------------------------------------------------------
def registrar(tag, titulo, lineas=None):
    """Una linea de bitacora en el canal de registro. Mensaje silencioso (sin push).
    Los TAGS ([OK] [CAMBIO] [ERROR] [PAUSA] [FIN]) los lee el vigilante."""
    token, canal = os.environ.get('DISCORD_TOKEN'), os.environ.get('DISCORD_LOG_CHANNEL_ID')
    if not token or not canal:
        return
    corrida = os.environ.get('GITHUB_RUN_NUMBER', '-')
    txt = f"[{tag}] #{corrida} {ahora().strftime('%d/%m %H:%M')} - {('(' + NOMBRE + ') ') if NOMBRE else ''}{titulo}"
    if lineas:
        txt += '\n' + '\n'.join(lineas)
    try:
        requests.post(f"https://discord.com/api/v10/channels/{canal}/messages",
                      headers={'Authorization': f'Bot {token}'},
                      json={'content': txt[:1900], 'flags': 4096},     # 4096 = SUPPRESS_NOTIFICATIONS
                      timeout=15)
    except Exception:
        pass


def lineas_materias(cfg, estado, resultados):
    out = []
    for m in cfg['materias']:
        e = estado.get(m['id'], {})
        if e.get('completo') and m['id'] not in resultados:
            out.append(f"- {m['nombre']}: lista (ya en tu grupo ideal)")
            continue
        if not m['activa']:
            continue
        r = resultados.get(m['id'])
        if not r:
            continue
        est = {'SIN_LUGAR': 'sin lugar', 'COMPLETO': 'lista', 'CAMBIO_OK': 'CAMBIADA',
               'NO_CONFIRMADO': 'NO CONFIRMADA', 'ERROR': 'ERROR'}.get(r['estado'], r['estado'])
        grupos = []
        for d in r['detalle']:
            mm = re.match(r"Grupo (\S+?)(?: \(.*?\))?: (CON LUGAR|bloqueado, sin lugar)"
                          r" \(cupo (\d+), preinscritos (\d+)", d)
            if mm:
                grupos.append(f"{mm.group(1)} {'LIBRE' if mm.group(2) == 'CON LUGAR' else 'lleno'} {mm.group(4)}/{mm.group(3)}")
        extra = ' | ' + ', '.join(grupos) if grupos else ''
        if r['estado'] == 'ERROR':
            extra = ' | ' + ' '.join(r['detalle'])[:200]
        out.append(f"- {m['nombre']}: {est}{extra}")
    return out


def avisar_discord(texto):
    token, canal = os.environ.get('DISCORD_TOKEN'), os.environ.get('DISCORD_CHANNEL_ID')
    if not token or not canal:
        return
    try:
        requests.post(f"https://discord.com/api/v10/channels/{canal}/messages",
                      headers={'Authorization': f'Bot {token}'},
                      json={'content': texto[:1900]}, timeout=15)
    except Exception:
        pass


def abrir_aviso(titulo, cuerpo, prefijo):
    if NOMBRE:
        titulo = f"({NOMBRE}) {titulo}"
    """Escribe un .txt en el Escritorio y lo abre con el Bloc de notas."""
    texto = '\n'.join(['=' * 64, f"  {titulo}", f"  {ahora().strftime('%d/%m/%Y %H:%M:%S')}", '=' * 64, ''] + cuerpo + ['', '=' * 64])
    avisar_discord('**' + titulo + '**\n```\n' + '\n'.join(cuerpo[:25]) + '\n```')
    nombre = f"UACJ_{prefijo}_{ahora().strftime('%Y%m%d_%H%M%S')}.txt"
    for carpeta in (carpeta_escritorio(), SCRIPT_DIR):
        ruta = os.path.join(carpeta, nombre)
        try:
            with open(ruta, 'w', encoding='utf-8-sig') as f:    # con BOM: el Bloc de notas lee bien los acentos
                f.write(texto + '\n')
            if hasattr(os, 'startfile'):
                os.startfile(ruta)
            return ruta
        except Exception:
            continue
    return None


def aviso_cambios(cambios, log_lines):
    cuerpo = []
    todo_ok = all(c['confirmado'] for c in cambios)
    for c in cambios:
        cuerpo += [
            f"Materia   : {c['materia']} ({c['clave']})",
            f"Resultado : {c['accion']} - {'CONFIRMADO EN EL PORTAL' if c['confirmado'] else 'NO CONFIRMADO'}",
            f"Antes     : {c['antes']}",
            f"Ahora     : {c['ahora']}",
            f"Horario   : {c['horario']}",
            f"Ubicacion : {c['ubicacion']}",
        ]
        if c['nota']:
            cuerpo.append(f"Nota      : {c['nota']}")
        cuerpo.append('')
    if todo_ok:
        cuerpo.append("Recuerda: el script GUARDA los cambios, pero NO presiona 'Procesar' ni genera la boleta de pago.")
    else:
        cuerpo.append("ATENCION: entra al portal y revisa tu proyecto ahora.")
    cuerpo += ['', '--- LOG ---'] + log_lines
    titulo = 'UACJ - CAMBIO REALIZADO Y CONFIRMADO' if todo_ok else 'UACJ - REVISA TU PROYECTO (NO SE PUDO CONFIRMAR)'
    abrir_aviso(titulo, cuerpo, 'CAMBIO' if todo_ok else 'REVISAR')


def heartbeat(estado_txt, lineas=None):
    try:
        with open(HEARTBEAT_FILE, 'w', encoding='utf-8-sig') as f:
            f.write(f"Ultima ejecucion : {ahora().strftime('%d/%m/%Y %H:%M:%S')}\n")
            f.write(f"Estado           : {estado_txt}\n")
            if lineas:
                f.write('\n' + '\n'.join(lineas) + '\n')
    except Exception:
        pass


def guardar_log(lines):
    try:
        os.makedirs(LOG_DIR, exist_ok=True)
        ruta = os.path.join(LOG_DIR, f"log_{ahora().strftime('%Y%m%d_%H%M%S')}.txt")
        with open(ruta, 'w', encoding='utf-8') as f:
            f.write('\n'.join(lines))
        viejos = sorted(x for x in os.listdir(LOG_DIR) if x.startswith('log_'))[:-MAX_LOGS]
        for v in viejos:
            try:
                os.remove(os.path.join(LOG_DIR, v))
            except OSError:
                pass
    except Exception:
        pass


# --------------------------------------------------------------------------
#  LOCK
# --------------------------------------------------------------------------
def adquirir_lock():
    try:
        if os.path.exists(LOCK_FILE) and (time.time() - os.path.getmtime(LOCK_FILE)) < LOCK_MAX_AGE:
            return False
        with open(LOCK_FILE, 'w') as f:
            f.write(str(os.getpid()))
        return True
    except OSError:
        return False


def liberar_lock():
    try:
        os.remove(LOCK_FILE)
    except OSError:
        pass


# --------------------------------------------------------------------------
#  MAIN
# --------------------------------------------------------------------------
def main(sesion=None):
    lines = []

    def log(m):
        l = f"[{ahora().strftime('%H:%M:%S')}] {m}"
        lines.append(l)
        try:
            print(l, flush=True)
        except Exception:
            pass

    if not adquirir_lock():
        print("Ya hay una ejecucion en curso. Saliendo.")
        return

    try:
        log(f"UACJ Monitor v10{(' - ' + NOMBRE) if NOMBRE else ''} - {ahora().strftime('%d/%m/%Y %H:%M')}")

        try:
            cfg = cargar_config()
        except Exception as e:
            log(f"ERROR DE CONFIGURACION: {e}")
            heartbeat("ERROR DE CONFIGURACION", [str(e)])
            registrar("ERROR", "Error de configuracion", [str(e)])
            guardar_log(lines)
            return

        estado = cargar_estado()

        # Si el portal rechazo la clave 2 veces seguidas, NO seguir intentando
        # (evita que la cuenta se bloquee) hasta que edites config.ini.
        pausa = estado.get('_pausa_login')
        if pausa is not None and abs(pausa - mtime_config()) < 0.01:
            log("PAUSADO: el portal rechazo tu usuario/contrasena. Corrige config.ini y guardalo para reanudar.")
            heartbeat("PAUSADO - CONTRASENA RECHAZADA", ["Edita config.ini, corrige la CLAVE y guarda el archivo."])
            registrar("PAUSA", "Monitor pausado: contrasena rechazada")
            guardar_log(lines)
            return

        activas = [m for m in cfg['materias']
                   if m['activa'] and not estado.get(m['id'], {}).get('completo')
                   and not estado.get(m['id'], {}).get('pausada')]
        if not activas:
            log("Nada que monitorear: todas las materias estan completas o desactivadas.")
            heartbeat("TODO COMPLETO", resumen_estado(cfg, estado, {}))
            todo_completo_y_fin(cfg, estado)
            guardar_log(lines)
            return

        portal = Portal(cfg['base_url'], sesion)
        try:
            soup_proy = portal.login(cfg['usuario'], cfg['clave'])
            estado.pop('_fallos_login', None)
            estado.pop('_pausa_login', None)
            log("Login exitoso.")
        except CredencialesInvalidas as e:
            estado['_fallos_login'] = estado.get('_fallos_login', 0) + 1
            log(f"LOGIN RECHAZADO ({estado['_fallos_login']}/2): {e}")
            if estado['_fallos_login'] >= 2:
                estado['_pausa_login'] = mtime_config()
                abrir_aviso("UACJ MONITOR PAUSADO",
                            ["El portal rechazo tu usuario o contrasena dos veces.",
                             "Para no bloquear tu cuenta, el monitor se detuvo.", "",
                             "Corrige la CLAVE en config.ini y guarda el archivo:",
                             "el monitor se reanuda solo."], 'PAUSADO')
            guardar_estado(estado)
            heartbeat("LOGIN RECHAZADO", [str(e)])
            registrar("PAUSA" if estado.get('_fallos_login', 0) >= 2 else "ERROR", "Login rechazado (" + str(estado.get('_fallos_login', 0)) + "/2)", [str(e)])
            guardar_log(lines)
            return
        except Exception as e:
            log(f"ERROR EN LOGIN: {e}")
            heartbeat("ERROR EN LOGIN (se reintenta en el siguiente ciclo)", [str(e)])
            registrar("ERROR", "No pude entrar al portal (se reintenta)", [str(e)[:300]])
            guardar_log(lines)
            return

        resultados, cambios = {}, []
        empalmes = []
        for mat in activas:
            if estado.get(mat['id'], {}).get('pausada'):          # pausada por empalme en esta misma corrida
                log(f"--- {mat['nombre']}: EN PAUSA por empalme de horario ---")
                continue
            log(f"--- {mat['nombre']} ({mat['clave']}) ---")
            try:
                res = procesar_materia(portal, mat, soup_proy, log)
            except Exception as e:
                log(f"  ERROR: {e}")
                log('  ' + traceback.format_exc().strip().splitlines()[-1])
                res = {'id': mat['id'], 'nombre': mat['nombre'], 'estado': 'ERROR',
                       'detalle': [f"Error: {e}"], 'cambio': None, 'soup': None, 'completo': False}
            for d in res['detalle']:
                log(f"  {d}")
            resultados[mat['id']] = res
            if res['soup'] is not None:
                soup_proy = res['soup']
            if res['cambio']:
                cambios.append(res['cambio'])
            if res['completo']:
                estado[mat['id']] = {'completo': True, 'fecha': ahora().strftime('%d/%m/%Y %H:%M:%S'),
                                     'detalle': res['detalle'][-2] if len(res['detalle']) > 1 else res['detalle'][0]}
            if res['completo'] and mat.get('empalma') and (not res['cambio'] or res['cambio']['confirmado']):
                nombres = {x['id']: x['nombre'] for x in cfg['materias']}
                for otro in mat['empalma']:
                    if otro in nombres and not estado.get(otro, {}).get('completo') and not estado.get(otro, {}).get('pausada'):
                        estado[otro] = {'pausada': True, 'fecha': ahora().strftime('%d/%m/%Y %H:%M:%S'),
                                        'motivo': f"Empalma con {mat['nombre']}"}
                        empalmes.append((mat['nombre'], nombres[otro]))
            guardar_estado(estado)       # se guarda al instante: si algo truena despues, no se pierde

        portal.logout(soup_proy)
        log("Sesion cerrada.")

        for tengo, pausada in empalmes:
            cuerpo = [f"Ya quedo en el proyecto: {tengo}.",
                      f"Esa materia se EMPALMA en horario con: {pausada}.",
                      f"Por eso {pausada} quedo EN PAUSA (el monitor ya no la busca).", "",
                      f"Decide un nuevo grupo para {pausada} y avisame para reactivarla."]
            abrir_aviso(f"UACJ - EMPALME: DECIDE OTRO GRUPO PARA {pausada}", cuerpo, 'EMPALME')
            registrar("AVISO", f"EMPALME: ya esta {tengo}; {pausada} quedo en pausa. Decide un nuevo grupo para {pausada}.")
        if cambios:
            aviso_cambios(cambios, lines)
            heartbeat("CAMBIO REALIZADO", resumen_estado(cfg, estado, resultados))
            if all(c['confirmado'] for c in cambios):
                registrar("CAMBIO", "CAMBIO DE GRUPO realizado y confirmado", lineas_materias(cfg, estado, resultados))
            else:
                registrar("ERROR", "Cambio hecho pero NO confirmado: revisa el portal", lineas_materias(cfg, estado, resultados))
            todo_completo_y_fin(cfg, estado)
        else:
            hay_error = any(r['estado'] == 'ERROR' for r in resultados.values())
            heartbeat("CON ERRORES EN ALGUNA MATERIA" if hay_error else "OK - SIN CAMBIOS",
                      resumen_estado(cfg, estado, resultados))
            registrar("ERROR" if hay_error else "OK",
                      "Revision con errores" if hay_error else "Revision completada",
                      lineas_materias(cfg, estado, resultados))
        guardar_log(lines)

    finally:
        liberar_lock()
        gc.collect()



def todo_completo_y_fin(cfg, estado):
    """Marca esta cuenta como terminada y escribe [FIN] solo cuando TODAS las cuentas terminaron."""
    if all(estado.get(m['id'], {}).get('completo') or estado.get(m['id'], {}).get('pausada')
           for m in cfg['materias'] if m['activa']):
        estado['_todo_completo'] = True
        guardar_estado(estado)
        otros = []
        for ruta in TODOS_ESTADOS:
            if os.path.abspath(ruta) == os.path.abspath(ESTADO_FILE):
                continue
            try:
                with open(ruta, encoding='utf-8') as f:
                    otros.append(bool(json.load(f).get('_todo_completo')))
            except Exception:
                otros.append(False)
        if all(otros):
            registrar("FIN", "Todas las materias de todas las cuentas estan completas. Monitor terminado.")
            return True
    return False


def resumen_estado(cfg, estado, resultados):
    out = []
    for m in cfg['materias']:
        e = estado.get(m['id'], {})
        if e.get('pausada'):
            out.append(f"[PAUSADA]  {m['nombre']}: {e.get('motivo', '')} ({e.get('fecha', '')})")
        elif e.get('completo'):
            out.append(f"[LISTA]    {m['nombre']}: {e.get('detalle', '')} ({e.get('fecha', '')})")
        elif not m['activa']:
            out.append(f"[APAGADA]  {m['nombre']}")
        else:
            r = resultados.get(m['id'])
            out.append(f"[BUSCANDO] {m['nombre']}")
            if r:
                out += [f"             {d}" for d in r['detalle']]
    return out


if __name__ == '__main__':
    main()
