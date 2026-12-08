"""Dispara el workflow 'api-documentation-workflow' (workflow_dispatch) por cada API Business.

Se documentan los repositorios 'business-*' de REPOS_TO_CREATE que existen en la organizacion:
tanto los creados en esta corrida (repos_creados.txt) como los que ya existian. Ver
docs/plan_invocar_api_documentation_workflow.md.
"""
import base64
import json
import logging
import os
import sys
import time

import requests

logging.basicConfig(level=logging.INFO, format='[LOG] %(message)s')

API_URL = 'https://api.github.com'
TIMEOUT = 30
INTENTOS = 3
ESPERA_PROPAGACION = 5  # segundos entre reintentos ante 404 de un repo recien creado
CODIGOS_TRANSITORIOS = {429, 500, 502, 503, 504}
VALORES_FALSOS = {'false', '0', 'no', 'off'}

API_TYPE = 'business'
API_STYLE = 'rest'
RAMA_DESIGN = 'design'


# --- Funciones puras ---------------------------------------------------------

def seleccionar_repos_business(repos_to_create: list[dict]) -> list[str]:
    """Repos con api_type == 'business', ordenados y sin duplicados (creados o no en la corrida)."""
    return sorted({
        str(item.get('repo', '')).strip()
        for item in repos_to_create
        if str(item.get('api_type', '')).strip().lower() == API_TYPE and str(item.get('repo', '')).strip()
    })


def origen_repo(repo: str, repos_creados: set[str]) -> str:
    """'creado' si el repo esta en repos_creados.txt; 'existente' en otro caso."""
    return 'creado' if repo in repos_creados else 'existente'


def decidir_publish_metadata(habilitado: bool, tiene_design: bool) -> bool:
    """True solo si la variable lo permite y el repo tiene rama 'design'."""
    return habilitado and tiene_design


def construir_payload(repo: str, ref: str, publish_metadata: bool) -> dict:
    """Cuerpo del POST .../dispatches. Los inputs de workflow_dispatch se envian como string."""
    return {
        'ref': ref,
        'inputs': {
            'api_style': API_STYLE,
            'repository_name': repo,
            'api_type': API_TYPE,
            'publish_metadata': 'true' if publish_metadata else 'false',
        },
    }


def texto_a_bool(valor: str | None, defecto: bool = True) -> bool:
    if valor is None or not valor.strip():
        return defecto
    return valor.strip().lower() not in VALORES_FALSOS


# --- Insumos -----------------------------------------------------------------

def cargar_repos_to_create(valor_b64: str) -> list[dict]:
    """Decodifica REPOS_TO_CREATE (base64 de un JSON con la lista de repos)."""
    if not valor_b64:
        return []
    try:
        datos = json.loads(base64.b64decode(valor_b64).decode())
    except (ValueError, json.JSONDecodeError) as error:
        raise ValueError(f"REPOS_TO_CREATE no contiene un JSON en base64 valido: {error}") from error
    if not isinstance(datos, list):
        raise ValueError("REPOS_TO_CREATE debe ser una lista JSON.")
    return datos


def cargar_repos_creados(path: str = 'repos_creados.txt') -> set[str]:
    """Primer campo de cada linea de repos_creados.txt; set vacio si el archivo no existe."""
    if not os.path.exists(path):
        return set()
    with open(path, encoding='utf-8') as archivo:
        return {linea.split(',')[0].strip() for linea in archivo if linea.strip()}


# --- GitHub ------------------------------------------------------------------

def _request(metodo, url, headers, intentos=INTENTOS, reintentar_404=False, **kwargs):
    """Llamada HTTP con timeout y reintentos ante errores transitorios (y 404 si se pide).
    Devuelve la ultima respuesta, o None si todas las llamadas fallaron por red."""
    respuesta = None
    for intento in range(1, intentos + 1):
        try:
            respuesta = requests.request(metodo, url, headers=headers, timeout=TIMEOUT, **kwargs)
        except requests.RequestException as error:
            logging.warning(f"{metodo} {url}: error de red ({error}), intento {intento}/{intentos}.")
            respuesta = None
        else:
            transitorio = respuesta.status_code in CODIGOS_TRANSITORIOS
            if not transitorio and not (reintentar_404 and respuesta.status_code == 404):
                return respuesta
            logging.warning(f"{metodo} {url}: {respuesta.status_code}, intento {intento}/{intentos}.")
        if intento < intentos:
            time.sleep(ESPERA_PROPAGACION * intento)
    return respuesta


def _detalle(respuesta) -> str:
    if respuesta is None:
        return 'sin respuesta (error de red)'
    return f"{respuesta.status_code} - {respuesta.text[:300]}"


def repo_existe(owner, repo, headers, recien_creado=False) -> tuple[str, str]:
    """('existe' | 'no_existe' | 'error', detalle). Un repo recien creado reintenta ante 404."""
    respuesta = _request('GET', f"{API_URL}/repos/{owner}/{repo}", headers, reintentar_404=recien_creado)
    if respuesta is not None and respuesta.status_code == 200:
        return 'existe', ''
    if respuesta is not None and respuesta.status_code == 404:
        return 'no_existe', 'El repositorio no existe o la GitHub App no tiene acceso.'
    return 'error', f"No se pudo consultar el repositorio: {_detalle(respuesta)}"


def rama_existe(owner, repo, rama, headers) -> bool:
    respuesta = _request('GET', f"{API_URL}/repos/{owner}/{repo}/branches/{rama}", headers)
    if respuesta is not None and respuesta.status_code == 200:
        return True
    if respuesta is None or respuesta.status_code != 404:
        logging.warning(f"No se pudo verificar la rama '{rama}' en '{repo}': {_detalle(respuesta)}")
    return False


def disparar_workflow(owner, repo_doc, workflow_file, payload, headers) -> tuple[bool, str]:
    url = f"{API_URL}/repos/{owner}/{repo_doc}/actions/workflows/{workflow_file}/dispatches"
    respuesta = _request('POST', url, headers, json=payload)
    if respuesta is not None and respuesta.status_code == 204:
        return True, ''
    return False, f"Dispatch rechazado: {_detalle(respuesta)}"


# --- Salidas -----------------------------------------------------------------

def escribir_resumen(resultados, url_workflow):
    path = os.getenv('GITHUB_STEP_SUMMARY')
    if not path:
        return
    lineas = [
        '### Documentación de APIs Business',
        '',
        f"Workflow: {url_workflow}",
        '',
        '| Repositorio | Origen | publish_metadata | Estado | Detalle |',
        '|---|---|---|---|---|',
    ]
    for r in resultados:
        detalle = (r['detalle'] or '').replace('|', '\\|').replace('\n', ' ')
        lineas.append(f"| {r['repo']} | {r['origen']} | {r['publish_metadata']} | {r['estado']} | {detalle} |")
    with open(path, 'a', encoding='utf-8') as archivo:
        archivo.write('\n'.join(lineas) + '\n')


def exportar_resultado(resultados):
    path = os.getenv('GITHUB_ENV')
    if not path:
        return
    with open(path, 'a', encoding='utf-8') as archivo:
        archivo.write(f"API_DOC_DISPATCH_RESULT={json.dumps(resultados, ensure_ascii=False)}\n")


# --- Orquestacion ------------------------------------------------------------

def main():
    token = os.getenv('GITHUB_TOKEN')
    owner = os.getenv('GITHUB_OWNER')
    workflow_file = (os.getenv('API_DOC_WORKFLOW_FILE') or '').strip() or 'workflows/sync-api-metadata.yaml'
    repo_doc = (os.getenv('API_DOC_REPO') or 'api-documentation-workflow').strip() or 'api-documentation-workflow'
    ref = (os.getenv('API_DOC_REF') or '').strip() or 'main'
    publicar = texto_a_bool(os.getenv('API_DOC_PUBLISH_METADATA'), defecto=True)

    if not token or not owner or not workflow_file:
        logging.error("Faltan variables de entorno: GITHUB_TOKEN, GITHUB_OWNER o API_DOC_WORKFLOW_FILE.")
        sys.exit(1)

    try:
        candidatos = seleccionar_repos_business(cargar_repos_to_create(os.getenv('REPOS_TO_CREATE', '')))
    except ValueError as error:
        logging.error(str(error))
        sys.exit(1)

    if not candidatos:
        logging.info("No hay APIs Business para documentar.")
        sys.exit(0)

    repos_creados = cargar_repos_creados()
    headers = {
        'Authorization': f"Bearer {token}",
        'Accept': 'application/vnd.github+json',
        'X-GitHub-Api-Version': '2022-11-28',
    }
    url_workflow = f"https://github.com/{owner}/{repo_doc}/actions/workflows/{workflow_file}"
    logging.info(f"APIs Business a documentar: {', '.join(candidatos)} (workflow {url_workflow}, ref {ref}).")

    resultados = []
    hubo_error = False
    for repo in candidatos:
        origen = origen_repo(repo, repos_creados)
        resultado = {'repo': repo, 'origen': origen, 'publish_metadata': '-', 'estado': '', 'detalle': ''}
        resultados.append(resultado)

        estado, detalle = repo_existe(owner, repo, headers, recien_creado=(origen == 'creado'))
        if estado != 'existe':
            resultado['origen'] = 'no existe' if estado == 'no_existe' else origen
            resultado['estado'] = 'omitido' if estado == 'no_existe' else 'error'
            resultado['detalle'] = detalle
            if estado == 'no_existe':
                logging.warning(f"'{repo}': {detalle} Se omite.")
            else:
                logging.error(f"'{repo}': {detalle}")
                hubo_error = True
            continue

        tiene_design = rama_existe(owner, repo, RAMA_DESIGN, headers) if publicar else False
        publish_metadata = decidir_publish_metadata(publicar, tiene_design)
        resultado['publish_metadata'] = 'true' if publish_metadata else 'false'
        aviso = ''
        if publicar and not tiene_design:
            aviso = f"Sin rama '{RAMA_DESIGN}': se documenta sin publicar metadata."
            logging.warning(f"'{repo}': {aviso}")

        ok, detalle = disparar_workflow(owner, repo_doc, workflow_file,
                                        construir_payload(repo, ref, publish_metadata), headers)
        if ok:
            resultado['estado'] = 'disparado'
            resultado['detalle'] = aviso
            logging.info(f"'{repo}' ({origen}): workflow de documentacion disparado "
                         f"(publish_metadata={resultado['publish_metadata']}).")
        else:
            resultado['estado'] = 'error'
            resultado['detalle'] = detalle
            logging.error(f"'{repo}': {detalle}")
            hubo_error = True

    escribir_resumen(resultados, url_workflow)
    exportar_resultado(resultados)
    sys.exit(1 if hubo_error else 0)


if __name__ == '__main__':
    main()
