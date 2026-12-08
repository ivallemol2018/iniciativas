"""Registra las APIs BS del Excel de la iniciativa en Inventario_APIs_BCP.xlsx, guardado en otro
repositorio (por defecto api-documentation-workflow). Agrega las APIs nuevas y actualiza las
existentes; nunca borra filas. Ver docs/plan_actualizar_inventario_apis.md.

Uso: python3 scripts/update_inventory.py --file iniciativa.xlsx
"""
import argparse
import base64
import io
import logging
import os
import re
import sys
import time
from copy import copy

import openpyxl
import pandas as pd
import requests
from openpyxl.utils import get_column_letter, range_boundaries

from validate_excel import (EXPECTED_COLUMNS, cabecera_valida, cargar_columnas_adicionales, normalizar,
                            texto_celda, validar_columnas_adicionales)

logging.basicConfig(level=logging.INFO, format='[LOG] %(message)s')

API_URL = 'https://api.github.com'
TIMEOUT = 60
INTENTOS = 3
ESPERA = 3  # segundos entre reintentos (se multiplica por el numero de intento)
CODIGOS_TRANSITORIOS = {429, 500, 502, 503, 504}

FILA_CABECERA = 2
PRIMERA_FILA_DATOS = 3

# Columnas del inventario (fila 2), en el orden de la plantilla.
COL_N = 'n'
COL_NOMBRE = 'Nombre del API'
COL_VERSION = 'Version'
COL_OWNER = 'Owner'
COL_ESTADO = 'Estado'
COL_FECHA = 'Fecha en Produccion'
COL_PETICIONES = 'Nro Peticiones'
COL_API_ID = 'ApiID'
COL_URL = 'URL Portal'
COLUMNAS_EXCEL_A_INVENTARIO = {  # columna final del Excel subido -> columna del inventario
    'Estandar': 'Estandar',
    'Clasificacion': 'Clasificacion',
    'Implementacion': 'Implementacion',
    'Capacidad Base': 'Capacidad Base',
    'Producto': 'Producto',
}
COLUMNAS_INVENTARIO = [COL_N, COL_NOMBRE, COL_VERSION, COL_OWNER, COL_ESTADO, COL_FECHA, COL_PETICIONES,
                       COL_API_ID, COL_URL] + list(COLUMNAS_EXCEL_A_INVENTARIO.values())


class RamaProtegidaError(Exception):
    """La rama destino rechaza el commit por reglas o proteccion (requiere bypass de la App)."""


# --- Funciones puras ---------------------------------------------------------

def clave_api(nombre) -> str:
    """Nombre normalizado para buscar la API: sin mayusculas, tildes ni espacios repetidos."""
    return ' '.join(normalizar(nombre).split())


def slug(texto) -> str:
    """kebab-case sin tildes ni caracteres especiales. 'Cuenta Corriente Ñandú' -> 'cuenta-corriente-nandu'."""
    return '-'.join(p for p in re.split(r'[^a-z0-9]+', normalizar(texto)) if p)


def extraer_version(nombre_api) -> str:
    """'API BS Customer Offer V1' -> 'V1'; '' si no termina en V<n>."""
    m = re.search(r'(?:^|\s)[Vv]([1-9][0-9]*)$', str(nombre_api).strip())
    return f"V{m.group(1)}" if m else ''


def calcular_api_id(capacidad_base, producto, version) -> str:
    """('Customer Offer', 'Consumer Loan', 'V1') -> 'bs-customer-offer-consumer-loan-v1'; '' si falta algun dato."""
    partes = [slug(capacidad_base), slug(producto), slug(version)]
    return 'bs-' + '-'.join(partes) if all(partes) else ''


def agrupar_por_api(df) -> list[dict]:
    """Una entrada por API con Tipo BS (primera fila del grupo), en el orden del Excel."""
    apis, vistas = [], set()
    for _, row in df.iterrows():
        if texto_celda(row.get('Tipo')).upper() != 'BS':
            continue
        nombre = texto_celda(row.get('API'))
        if not nombre or clave_api(nombre) in vistas:
            continue
        vistas.add(clave_api(nombre))
        api = {
            'nombre': nombre,
            'version': extraer_version(nombre),
            'owner': texto_celda(row.get('Owner')),
        }
        for col_excel, col_inv in COLUMNAS_EXCEL_A_INVENTARIO.items():
            api[col_inv] = texto_celda(row.get(col_excel))
        api['api_id'] = calcular_api_id(api['Capacidad Base'], api['Producto'], api['version'])
        apis.append(api)
    return apis


def mapa_columnas(ws, fila_cabecera=FILA_CABECERA) -> dict[str, int]:
    """Columna del inventario (nombre canonico) -> indice (1-based). ValueError si falta alguna."""
    encontradas = {}
    for celda in ws[fila_cabecera]:
        if celda.value is not None and str(celda.value).strip():
            encontradas.setdefault(normalizar(celda.value), celda.column)
    faltantes = [c for c in COLUMNAS_INVENTARIO if normalizar(c) not in encontradas]
    if faltantes:
        raise ValueError(f"El inventario no tiene las columnas: {', '.join(faltantes)} (fila {fila_cabecera}).")
    return {c: encontradas[normalizar(c)] for c in COLUMNAS_INVENTARIO}


def _valor(ws, fila, col):
    return texto_celda(ws.cell(row=fila, column=col).value)


def _copiar_estilo_fila(ws, origen, destino):
    for col in range(1, ws.max_column + 1):
        src = ws.cell(row=origen, column=col)
        if src.has_style:
            ws.cell(row=destino, column=col)._style = copy(src._style)
    alto = ws.row_dimensions[origen].height
    if alto is not None:
        ws.row_dimensions[destino].height = alto


def _ampliar_rangos(ws, ultima_fila):
    """Amplia filtros y tablas de Excel para incluir las filas nuevas (si existen)."""
    if ws.auto_filter.ref:
        c1, f1, c2, f2 = range_boundaries(ws.auto_filter.ref)
        if ultima_fila > f2:
            ws.auto_filter.ref = f"{get_column_letter(c1)}{f1}:{get_column_letter(c2)}{ultima_fila}"
    for tabla in ws.tables.values():
        c1, f1, c2, f2 = range_boundaries(tabla.ref)
        if ultima_fila > f2:
            tabla.ref = f"{get_column_letter(c1)}{f1}:{get_column_letter(c2)}{ultima_fila}"


def aplicar_apis(ws, apis, estado_inicial='design') -> list[dict]:
    """Agrega o actualiza filas de la hoja (en memoria). Devuelve
    [{'api', 'accion': 'agregada'|'actualizada'|'sin cambios', 'campos': [...], 'avisos': [...]}]."""
    cols = mapa_columnas(ws)
    filas_por_api, ultima, max_n = {}, FILA_CABECERA, 0
    for fila in range(PRIMERA_FILA_DATOS, ws.max_row + 1):
        nombre = _valor(ws, fila, cols[COL_NOMBRE])
        if not nombre:
            continue
        filas_por_api.setdefault(clave_api(nombre), fila)
        ultima = fila
        n = ws.cell(row=fila, column=cols[COL_N]).value
        if isinstance(n, (int, float)) and not isinstance(n, bool):
            max_n = max(max_n, int(n))

    cambios = []
    for api in apis:
        avisos = [] if api['api_id'] else [f"No se calculó el ApiID de '{api['nombre']}': faltan "
                                           "'Capacidad Base', 'Producto' o la versión al final del nombre."]
        fila = filas_por_api.get(clave_api(api['nombre']))
        if fila is None:
            fila = ultima + 1
            if ultima >= PRIMERA_FILA_DATOS:  # estilo de la ultima fila de datos (formato de fecha, bordes...)
                _copiar_estilo_fila(ws, ultima, fila)
            max_n += 1
            valores = {
                COL_N: max_n,
                COL_NOMBRE: api['nombre'],
                COL_VERSION: api['version'] or None,
                COL_OWNER: api['owner'] or None,
                COL_ESTADO: estado_inicial,
                COL_API_ID: api['api_id'] or None,
            }
            valores.update({c: api[c] or None for c in COLUMNAS_EXCEL_A_INVENTARIO.values()})
            for col, valor in valores.items():
                ws.cell(row=fila, column=cols[col]).value = valor
            filas_por_api[clave_api(api['nombre'])] = fila
            ultima = fila
            cambios.append({'api': api['nombre'], 'accion': 'agregada', 'campos': [], 'avisos': avisos})
            continue

        # API existente: se actualizan solo los datos que vienen del Excel y tienen valor.
        nuevos = {COL_VERSION: api['version'], COL_OWNER: api['owner']}
        nuevos.update({c: api[c] for c in COLUMNAS_EXCEL_A_INVENTARIO.values()})
        if not _valor(ws, fila, cols[COL_API_ID]):
            nuevos[COL_API_ID] = api['api_id']
        campos = []
        for col, valor in nuevos.items():
            if valor and _valor(ws, fila, cols[col]) != valor:
                ws.cell(row=fila, column=cols[col]).value = valor
                campos.append(col)
        cambios.append({'api': api['nombre'], 'accion': 'actualizada' if campos else 'sin cambios',
                        'campos': campos, 'avisos': avisos})

    _ampliar_rangos(ws, ultima)
    _avisar_api_id_duplicados(ws, cols, cambios)
    return cambios


def _avisar_api_id_duplicados(ws, cols, cambios):
    por_id = {}
    for fila in range(PRIMERA_FILA_DATOS, ws.max_row + 1):
        api_id, nombre = _valor(ws, fila, cols[COL_API_ID]).lower(), _valor(ws, fila, cols[COL_NOMBRE])
        if api_id and nombre:
            por_id.setdefault(api_id, []).append(nombre)
    for cambio in cambios:
        for api_id, nombres in por_id.items():
            if len(nombres) > 1 and cambio['api'] in nombres:
                otros = [n for n in nombres if n != cambio['api']]
                cambio['avisos'].append(f"ApiID '{api_id}' duplicado con: {', '.join(otros)}.")


# --- Excel subido ------------------------------------------------------------

def leer_excel(path) -> tuple[pd.DataFrame | None, list[str]]:
    """DataFrame con las columnas estandarizadas y la lista de errores que impiden usarlo."""
    columnas_adicionales = cargar_columnas_adicionales()
    todas = list(EXPECTED_COLUMNS) + [c['nombre'] for c in columnas_adicionales]
    df = pd.read_excel(path, engine='openpyxl')
    actuales = [str(c) for c in df.columns]
    if not cabecera_valida(actuales, todas):
        return None, [f"Cabecera inválida: se esperaban las columnas {', '.join(todas)}."]
    df.columns = todas + actuales[len(todas):]
    errores = [f"Fila {fila}: {msg}" for fila, msg in validar_columnas_adicionales(df, columnas_adicionales)]
    return df, errores


# --- GitHub ------------------------------------------------------------------

def _request(metodo, url, headers, **kwargs):
    respuesta = None
    for intento in range(1, INTENTOS + 1):
        try:
            respuesta = requests.request(metodo, url, headers=headers, timeout=TIMEOUT, **kwargs)
        except requests.RequestException as error:
            logging.warning(f"{metodo} {url}: error de red ({error}), intento {intento}/{INTENTOS}.")
            respuesta = None
        else:
            if respuesta.status_code not in CODIGOS_TRANSITORIOS:
                return respuesta
            logging.warning(f"{metodo} {url}: {respuesta.status_code}, intento {intento}/{INTENTOS}.")
        if intento < INTENTOS:
            time.sleep(ESPERA * intento)
    return respuesta


def _detalle(respuesta) -> str:
    return 'sin respuesta (error de red)' if respuesta is None else f"{respuesta.status_code} - {respuesta.text[:300]}"


def descargar_inventario(owner, repo, path, rama, headers) -> tuple[bytes, str]:
    """(contenido, sha). El binario se descarga por su blob para que coincida con el 'sha'."""
    meta = _request('GET', f"{API_URL}/repos/{owner}/{repo}/contents/{path}", headers, params={'ref': rama})
    if meta is None or meta.status_code != 200:
        raise RuntimeError(f"No se pudo leer '{path}' en '{repo}' (rama '{rama}'): {_detalle(meta)}")
    sha = meta.json()['sha']
    blob = _request('GET', f"{API_URL}/repos/{owner}/{repo}/git/blobs/{sha}",
                    {**headers, 'Accept': 'application/vnd.github.raw'})
    if blob is None or blob.status_code != 200:
        raise RuntimeError(f"No se pudo descargar el contenido de '{path}': {_detalle(blob)}")
    return blob.content, sha


def _es_rechazo_por_reglas(respuesta) -> bool:
    texto = (respuesta.text or '').lower()
    return any(p in texto for p in ('rule', 'protected', 'pull request'))


def subir_inventario(owner, repo, path, rama, contenido, sha, mensaje, headers) -> bool:
    """True si se subio; False si el 'sha' quedo desactualizado (otra corrida escribio antes)."""
    payload = {'message': mensaje, 'content': base64.b64encode(contenido).decode(), 'sha': sha, 'branch': rama}
    respuesta = _request('PUT', f"{API_URL}/repos/{owner}/{repo}/contents/{path}", headers, json=payload)
    if respuesta is not None and respuesta.status_code in (200, 201):
        return True
    if respuesta is not None and respuesta.status_code in (409, 422):
        if _es_rechazo_por_reglas(respuesta):
            raise RamaProtegidaError(
                f"La rama '{rama}' de '{repo}' rechazó el commit por sus reglas de protección: agregar la "
                f"GitHub App a la lista de bypass del ruleset. Detalle: {_detalle(respuesta)}")
        return False
    raise RuntimeError(f"No se pudo subir '{path}' a '{repo}': {_detalle(respuesta)}")


def mensaje_commit(cambios, pr_number, pr_url) -> str:
    titulo = f"chore(inventario): registrar APIs del PR #{pr_number} de iniciativas" if pr_number \
        else "chore(inventario): registrar APIs de iniciativas"
    lineas = [titulo, '']
    for accion in ('agregada', 'actualizada'):
        for c in cambios:
            if c['accion'] == accion:
                detalle = f" ({', '.join(c['campos'])})" if c['campos'] else ''
                lineas.append(f"- {accion}: {c['api']}{detalle}")
    if pr_url:
        lineas += ['', pr_url]
    return '\n'.join(lineas)


def escribir_resumen(cambios, destino):
    path = os.getenv('GITHUB_STEP_SUMMARY')
    if not path:
        return
    lineas = ['### Inventario de APIs', '', f"Destino: {destino}", '',
              '| API | Acción | Campos | Avisos |', '|---|---|---|---|']
    for c in cambios:
        lineas.append(f"| {c['api']} | {c['accion']} | {', '.join(c['campos'])} | {' '.join(c['avisos'])} |")
    with open(path, 'a', encoding='utf-8') as archivo:
        archivo.write('\n'.join(lineas) + '\n')


# --- Orquestacion ------------------------------------------------------------

def _config():
    def var(nombre, defecto):
        return (os.getenv(nombre) or '').strip() or defecto
    return {
        'token': os.getenv('GITHUB_TOKEN'),
        'owner': os.getenv('GITHUB_OWNER'),
        'repo': var('INVENTORY_REPO', 'api-documentation-workflow'),
        'path': var('INVENTORY_PATH', '.github/scripts/reports/Inventario_APIs_BCP.xlsx'),
        'rama': var('INVENTORY_BRANCH', 'main'),
        'hoja': var('INVENTORY_SHEET', 'inventario'),
        'estado': var('INVENTORY_DEFAULT_ESTADO', 'design'),
        'pr_number': var('PR_NUMBER', ''),
        'pr_url': var('PR_URL', ''),
    }


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--file', required=True, help='Excel de la iniciativa')
    args = parser.parse_args()
    cfg = _config()

    if not cfg['token'] or not cfg['owner']:
        logging.error("Faltan las variables de entorno GITHUB_TOKEN o GITHUB_OWNER.")
        sys.exit(1)

    try:
        df, errores = leer_excel(args.file)
    except Exception as error:  # archivo ilegible o configuracion invalida
        logging.error(f"No se pudo leer el Excel '{args.file}': {error}")
        sys.exit(1)
    if errores:
        for error in errores:
            logging.error(error)
        logging.error("El Excel tiene errores: no se actualiza el inventario.")
        sys.exit(1)

    apis = agrupar_por_api(df)
    if not apis:
        logging.info("No hay APIs BS para el inventario.")
        sys.exit(0)
    logging.info(f"APIs BS a registrar: {', '.join(a['nombre'] for a in apis)}")

    headers = {
        'Authorization': f"Bearer {cfg['token']}",
        'Accept': 'application/vnd.github+json',
        'X-GitHub-Api-Version': '2022-11-28',
    }
    destino = f"{cfg['owner']}/{cfg['repo']}@{cfg['rama']}:{cfg['path']}"

    try:
        for intento in range(1, INTENTOS + 1):
            contenido, sha = descargar_inventario(cfg['owner'], cfg['repo'], cfg['path'], cfg['rama'], headers)
            wb = openpyxl.load_workbook(io.BytesIO(contenido))
            if cfg['hoja'] not in wb.sheetnames:
                raise ValueError(f"El inventario no tiene la hoja '{cfg['hoja']}' (hojas: {', '.join(wb.sheetnames)}).")
            cambios = aplicar_apis(wb[cfg['hoja']], apis, cfg['estado'])
            for c in cambios:
                logging.info(f"{c['api']}: {c['accion']} {', '.join(c['campos'])}".rstrip())
                for aviso in c['avisos']:
                    logging.warning(aviso)

            if all(c['accion'] == 'sin cambios' for c in cambios):
                logging.info("El inventario ya está al día: no se hace commit.")
                escribir_resumen(cambios, destino)
                sys.exit(0)

            salida = io.BytesIO()
            wb.save(salida)
            mensaje = mensaje_commit(cambios, cfg['pr_number'], cfg['pr_url'])
            if subir_inventario(cfg['owner'], cfg['repo'], cfg['path'], cfg['rama'],
                                salida.getvalue(), sha, mensaje, headers):
                logging.info(f"Inventario actualizado en {destino}.")
                escribir_resumen(cambios, destino)
                sys.exit(0)
            logging.warning(f"El inventario cambió mientras se actualizaba (intento {intento}/{INTENTOS}); "
                            "se vuelve a descargar.")
            time.sleep(ESPERA * intento)
        logging.error("No se pudo actualizar el inventario: siguió cambiando en todos los intentos.")
    except RamaProtegidaError as error:
        logging.error(str(error))
    except (RuntimeError, ValueError, KeyError) as error:
        logging.error(str(error))
    sys.exit(1)


if __name__ == '__main__':
    main()
