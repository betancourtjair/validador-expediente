#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Mini aplicación web para el Validador de Expediente de Reclutamiento.

A diferencia del validador_expediente.html de la primera versión (que corría
100% en el navegador), esta parte SÍ necesita un servidor con Python porque
hace OCR y lectura de PDFs en el servidor — eso no se puede hacer de forma
confiable solo con JavaScript en el navegador para documentos escaneados.

La app está dividida en una página de inicio y 3 secciones (cada una es su
propia página, no pestañas de JavaScript, para mantenerlo simple):

  /            Inicio: instrucciones en español, sin usuario ni contraseña.
  /individual  Carga de UN candidato (nombre + RFC + CURP + documentos).
               Sin usuario ni contraseña. El Excel generado NO se descarga
               aquí: se guarda para que el equipo de reclutamiento lo
               descargue después desde /descargas. Los documentos PDF
               originales que subió el candidato TAMBIÉN se guardan, en un
               ZIP aparte, para que el equipo los pueda descargar sin tener
               que pedírselos otra vez al candidato.
  /lote        Carga masiva por ZIP (hasta 10 candidatos). Solo para el
               equipo de reclutamiento -pide usuario y contraseña-. El Excel
               consolidado SÍ se descarga de inmediato aquí, y ADEMÁS se
               guarda en /descargas (catalogado como "Candidatos varios")
               por si se necesita volver a bajarlo después. (Aquí no aplica
               guardar un ZIP de documentos originales por separado: cada
               candidato de la carga masiva YA se sube como un ZIP.)
  /descargas   Lista y descarga los expedientes generados por /individual
               -con opción de bajar también el ZIP de sus documentos
               originales-, más los Excel consolidados de /lote (catalogados
               como "Candidatos varios"). Solo para el equipo de
               reclutamiento -pide usuario y contraseña-. Los archivos se
               eliminan automáticamente a los 30 días.

Cómo correrlo
--------------
    pip install flask pdfplumber pytesseract pdf2image openpyxl google-cloud-storage
    (y en el sistema: tesseract-ocr, tesseract-ocr-spa, poppler-utils)

    python3 app.py

Abre http://localhost:5000 en el navegador.

Para montarlo en tu página web necesitas un hosting que soporte Python
(Render, Cloud Run, un VPS con Gunicorn + Nginx, etc.) — no es un simple
archivo HTML que se sube a cualquier hosting estático.
"""

import base64
import datetime
import json
import os
import queue
import re
import secrets
import shutil
import sys
import tempfile
import threading
import time
import urllib.parse
import zipfile
from functools import wraps

from flask import Flask, request, render_template_string, Response, stream_with_context

import validador_expediente as ve

try:
    from zoneinfo import ZoneInfo
    _ZONA_CDMX = ZoneInfo("America/Mexico_City")
except Exception:
    # Si el contenedor no trae la base de datos de zonas horarias (IANA
    # tzdata), no queremos que la app truene: se muestra la hora tal cual
    # (normalmente UTC) en vez de la de CDMX.
    _ZONA_CDMX = None


def _a_hora_cdmx(fecha):
    """Convierte un datetime a la hora local de Ciudad de México, para
    mostrarlo en pantalla (columna "Generado" de /descargas). Si el datetime
    no trae zona horaria (naive), se asume que es UTC -que es como corre el
    contenedor en Cloud Run- antes de convertir."""
    if fecha is None or not hasattr(fecha, "tzinfo") or _ZONA_CDMX is None:
        return fecha
    if fecha.tzinfo is None:
        fecha = fecha.replace(tzinfo=datetime.timezone.utc)
    return fecha.astimezone(_ZONA_CDMX)


app = Flask(__name__)

# ---------------------------------------------------------------------------
# Usuarios autorizados (equipo de reclutamiento), vía HTTP Basic Auth.
# ---------------------------------------------------------------------------
# Se pueden sobrescribir con la variable de entorno APP_USUARIOS, con el
# formato "correo1:clave1,correo2:clave2,...". Si no se configura nada, se
# usan estas cuentas (las del equipo de Fitness Para Todos) por default.
def _cargar_usuarios_autorizados():
    variable = os.environ.get("APP_USUARIOS", "").strip()
    usuarios = {}
    if variable:
        for par in variable.split(","):
            par = par.strip()
            if ":" in par:
                correo, clave = par.split(":", 1)
                correo = correo.strip().lower()
                if correo:
                    usuarios[correo] = clave
    if not usuarios:
        usuarios = {
            "carlos.diaz@fpt.com.mx": "PlanetFitness$01",
            "angelica.fuentes@fpt.com.mx": "PlanetFitness$01",
            "jessica.otamendi@fpt.com.mx": "PlanetFitness$01",
            "jair@fpt.com.mx": "Fabiola$01",
            "carmina.gonzalez@fpt.com.mx": "PlanetFitness$01",
            "maria.loyde@fpt.com.mx": "PlanetFitness$01",
            "jeniffer.mendoza@fpt.com.mx": "PlanetFitness$01",
        }
    return usuarios


USUARIOS_AUTORIZADOS = _cargar_usuarios_autorizados()


def requiere_login(f):
    @wraps(f)
    def decorado(*args, **kwargs):
        auth = request.authorization
        correo = (auth.username or "").strip().lower() if auth else ""
        clave_esperada = USUARIOS_AUTORIZADOS.get(correo)
        credenciales_ok = (
            auth is not None
            and clave_esperada is not None
            and secrets.compare_digest(auth.password or "", clave_esperada)
        )
        if not credenciales_ok:
            return Response(
                "Acceso restringido. Ingresa el usuario y contraseña del equipo de reclutamiento.",
                401,
                {"WWW-Authenticate": 'Basic realm="Validador de expediente"'},
            )
        return f(*args, **kwargs)

    return decorado


CAMPOS_DOCUMENTOS = [
    ("cv", "CV", True),
    ("ine", "INE (ambos lados en 1 PDF)", True),
    ("comprobante_domicilio", "Comprobante de domicilio", True),
    ("comprobante_estudios", "Certificado de estudios", True),
    ("curp", "CURP", True),
    ("csf", "CSF (ambos lados en 1 PDF)", True),
    ("nss", "NSS", True),
    ("cuenta_bancaria", "Cuenta bancaria (carátula)", True),
    ("infonavit", "Aviso de retención Infonavit", False),
    ("fonacot", "Aviso de retención Fonacot", False),
    ("certificado_medico", "Certificado médico", False),
    ("certificado_instructor", "Certificado de entrenador / barbero / estilista", False),
    ("constancia_laboral", "Constancia(s) laboral(es)", False),
]

# ---------------------------------------------------------------------------
# Almacenamiento de los expedientes individuales (para la página /descargas)
# ---------------------------------------------------------------------------
# En producción (Cloud Run) esto se guarda en un bucket de Google Cloud
# Storage -indispensable porque Cloud Run puede correr varias instancias (o
# reiniciar la única que haya) y el disco local NO se comparte entre ellas;
# si se guardara solo en disco, la página de Documentos a veces "no
# encontraría" un archivo que sí se generó, según qué instancia atendiera
# cada petición. El borrado automático a los 30 días se configura como una
# regla de "lifecycle" del propio bucket (más confiable que borrarlo desde
# el código: funciona aunque nadie visite la página en varios días).
#
# Para desarrollo/pruebas locales (sin GCS_BUCKET_EXPEDIENTES configurada)
# se cae de vuelta a guardar los archivos en disco, para poder probar todo
# el flujo sin necesitar credenciales de Google Cloud.
GCS_BUCKET_EXPEDIENTES = os.environ.get("GCS_BUCKET_EXPEDIENTES", "").strip()
_cliente_gcs_cache = None
ALMACEN_LOCAL_DIR = os.path.join(tempfile.gettempdir(), "expedientes_individuales")
os.makedirs(ALMACEN_LOCAL_DIR, exist_ok=True)


def _cliente_gcs():
    global _cliente_gcs_cache
    if _cliente_gcs_cache is None:
        from google.cloud import storage  # import perezoso: no hace falta si no hay bucket configurado
        _cliente_gcs_cache = storage.Client()
    return _cliente_gcs_cache


def _nombre_archivo_seguro(texto):
    base = re.sub(r"[^A-Za-z0-9]+", "_", texto or "candidato").strip("_")
    return (base or "candidato")[:60]


def _guardar_archivo_individual(ruta_local, nombre_interno, nombre_candidato, content_type, reclutador=None):
    """Función interna que hace el guardado real (a GCS, o a disco local si
    no hay bucket configurado) de un archivo ya generado, bajo el nombre
    interno indicado. La usan tanto guardar_expediente_individual() (el
    Excel del expediente) como guardar_documentos_originales() (el ZIP con
    los PDFs que subió el candidato). 'reclutador' es opcional -solo se usa
    para el Excel consolidado de la carga masiva, que sí pide ese dato en el
    formulario- y si se manda queda guardado junto con el nombre del
    candidato para poder mostrarlo después en /descargas."""
    metadatos = {"candidato": nombre_candidato}
    if reclutador:
        metadatos["reclutador"] = reclutador
    if GCS_BUCKET_EXPEDIENTES:
        bucket = _cliente_gcs().bucket(GCS_BUCKET_EXPEDIENTES)
        blob = bucket.blob(f"individuales/{nombre_interno}")
        blob.metadata = metadatos
        blob.upload_from_filename(ruta_local, content_type=content_type)
    else:
        destino = os.path.join(ALMACEN_LOCAL_DIR, nombre_interno)
        shutil.copyfile(ruta_local, destino)
        with open(destino + ".meta.json", "w", encoding="utf-8") as fh:
            json.dump(metadatos, fh, ensure_ascii=False)


def guardar_expediente_individual(ruta_local_xlsx, nombre_candidato, reclutador=None):
    """Guarda un Excel ya generado para que el equipo de reclutamiento lo
    descargue después desde /descargas. Se usa tanto para un expediente de
    UN candidato (carga individual, nombre_candidato = su nombre) como para
    el Excel consolidado de la carga masiva (nombre_candidato = "Candidatos
    varios", ya que ese archivo trae varios candidatos adentro; en ese caso
    'reclutador' trae el nombre de quien subió la tanda, capturado en el
    formulario de /lote). Regresa el nombre interno con el que quedó
    guardado."""
    marca = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    nombre_interno = f"{marca}_{_nombre_archivo_seguro(nombre_candidato)}.xlsx"
    _guardar_archivo_individual(
        ruta_local_xlsx,
        nombre_interno,
        nombre_candidato,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        reclutador=reclutador,
    )
    return nombre_interno


def guardar_documentos_originales(rutas, nombre_candidato, nombre_interno_excel):
    """Empaqueta en un ZIP los documentos PDF originales que subió el
    candidato en la carga individual (los mismos que ya se validaron) y lo
    guarda junto al Excel de su expediente, para que el equipo de
    reclutamiento los pueda descargar después desde /descargas sin tener
    que pedírselos otra vez al candidato. Solo tiene sentido para /individual
    -la carga masiva no la usa, porque ahí cada candidato ya se sube como un
    ZIP y ese no es el que se quiere ofrecer para descargar de vuelta-.

    Usa el mismo "nombre interno" que el Excel del expediente (mismo
    timestamp y candidato) pero con extensión .zip, para poder emparejarlos
    después en listar_expedientes_individuales(). Regresa el nombre interno
    del ZIP con el que quedó guardado."""
    if not nombre_interno_excel.endswith(".xlsx"):
        raise ValueError("nombre_interno_excel debe terminar en .xlsx")
    nombre_interno_zip = nombre_interno_excel[: -len(".xlsx")] + ".zip"
    ruta_zip = os.path.join(tempfile.gettempdir(), nombre_interno_zip)
    try:
        with zipfile.ZipFile(ruta_zip, "w", zipfile.ZIP_DEFLATED) as zf:
            for ruta in rutas:
                if os.path.isfile(ruta):
                    zf.write(ruta, arcname=os.path.basename(ruta))
        _guardar_archivo_individual(ruta_zip, nombre_interno_zip, nombre_candidato, "application/zip")
    finally:
        if os.path.exists(ruta_zip):
            os.remove(ruta_zip)
    return nombre_interno_zip


def listar_expedientes_individuales():
    """Regresa la lista de expedientes guardados (más reciente primero),
    como dicts {nombre_interno, candidato, fecha, zip_disponible, reclutador}.
    zip_disponible trae el nombre interno del ZIP con los documentos
    originales si existe (solo puede existir para expedientes de la carga
    individual; ver guardar_documentos_originales), o None si no hay uno.
    reclutador trae el nombre de quien subió la tanda (solo aplica a los
    Excel consolidados de la carga masiva; ver /lote), o None si no se
    guardó ese dato (expedientes individuales, o lotes de antes de este
    cambio)."""
    resultados = []
    if GCS_BUCKET_EXPEDIENTES:
        bucket = _cliente_gcs().bucket(GCS_BUCKET_EXPEDIENTES)
        blobs = list(bucket.list_blobs(prefix="individuales/"))
        nombres_zip = {
            blob.name.split("/", 1)[-1] for blob in blobs if blob.name.endswith(".zip")
        }
        for blob in blobs:
            nombre_interno = blob.name.split("/", 1)[-1]
            if not nombre_interno or not nombre_interno.endswith(".xlsx"):
                continue
            metadatos = blob.metadata or {}
            candidato = metadatos.get("candidato") or nombre_interno
            fecha = blob.time_created or datetime.datetime.now(datetime.timezone.utc)
            nombre_interno_zip = nombre_interno[: -len(".xlsx")] + ".zip"
            resultados.append({
                "nombre_interno": nombre_interno,
                "candidato": candidato,
                "fecha": fecha,
                "zip_disponible": nombre_interno_zip if nombre_interno_zip in nombres_zip else None,
                "reclutador": metadatos.get("reclutador") or None,
                "folio": folio_de_expediente(nombre_interno),
            })
    else:
        for nombre_archivo in os.listdir(ALMACEN_LOCAL_DIR):
            if not nombre_archivo.endswith(".xlsx"):
                continue
            ruta = os.path.join(ALMACEN_LOCAL_DIR, nombre_archivo)
            candidato = nombre_archivo
            reclutador = None
            meta_path = ruta + ".meta.json"
            if os.path.exists(meta_path):
                try:
                    with open(meta_path, encoding="utf-8") as fh:
                        metadatos = json.load(fh)
                    candidato = metadatos.get("candidato") or nombre_archivo
                    reclutador = metadatos.get("reclutador") or None
                except Exception:
                    pass
            nombre_interno_zip = nombre_archivo[: -len(".xlsx")] + ".zip"
            zip_existe = os.path.isfile(os.path.join(ALMACEN_LOCAL_DIR, nombre_interno_zip))
            resultados.append({
                "nombre_interno": nombre_archivo,
                "candidato": candidato,
                "fecha": datetime.datetime.fromtimestamp(os.path.getmtime(ruta)),
                "zip_disponible": nombre_interno_zip if zip_existe else None,
                "reclutador": reclutador,
                "folio": folio_de_expediente(nombre_archivo),
            })
    resultados.sort(key=lambda r: r["fecha"], reverse=True)
    return resultados


_NOMBRE_INTERNO_RE = re.compile(r"^(\d{8})_(\d{6})_")


def folio_de_expediente(nombre_interno):
    """Folio corto que ve el candidato al terminar su carga y que el equipo de
    reclutamiento puede buscar en Documentos. Se deriva del nombre interno del
    archivo (fecha y hora de guardado, en UTC), así que no hace falta guardarlo
    aparte y también existe para los expedientes de antes de este cambio.
    Ejemplo: '20261215_175219_Alan_...xlsx' -> 'FPT-20261215-175219'."""
    m = _NOMBRE_INTERNO_RE.match(nombre_interno or "")
    return f"FPT-{m.group(1)}-{m.group(2)}" if m else ""


def verificar_guardado(nombre_interno, tam_esperado=None):
    """Vuelve a consultar el almacén (bucket, o disco en pruebas locales) para
    comprobar que el archivo recién guardado de verdad existe y, si se da
    tam_esperado, que pesa exactamente eso. Se usa antes de decirle al
    candidato 'Listo': así nunca se confirma algo que no quedó guardado."""
    try:
        if GCS_BUCKET_EXPEDIENTES:
            blob = _cliente_gcs().bucket(GCS_BUCKET_EXPEDIENTES).get_blob(f"individuales/{nombre_interno}")
            tam = blob.size if blob is not None else None
        else:
            ruta = os.path.join(ALMACEN_LOCAL_DIR, nombre_interno)
            tam = os.path.getsize(ruta) if os.path.isfile(ruta) else None
        if tam is None or tam <= 0:
            return False
        return tam_esperado is None or tam == tam_esperado
    except Exception:
        return False


def abrir_expediente_individual(nombre_interno):
    """Como leer_expediente_individual(), pero en vez de cargar todo el archivo
    en memoria regresa (generador_de_trozos, tamaño_en_bytes), o None si no
    existe. Es para poder mandar ZIP grandes: Cloud Run rechaza con un 500 las
    respuestas normales de más de 32 MiB, pero no las que se mandan por
    trozos (streaming)."""
    if (
        not nombre_interno
        or "/" in nombre_interno
        or ".." in nombre_interno
        or not nombre_interno.endswith((".xlsx", ".zip"))
    ):
        return None
    tam_trozo = 1024 * 1024
    if GCS_BUCKET_EXPEDIENTES:
        bucket = _cliente_gcs().bucket(GCS_BUCKET_EXPEDIENTES)
        blob = bucket.get_blob(f"individuales/{nombre_interno}")
        if blob is None:
            return None

        def trozos_gcs():
            with blob.open("rb", chunk_size=4 * tam_trozo) as fh:
                while True:
                    trozo = fh.read(tam_trozo)
                    if not trozo:
                        break
                    yield trozo

        return trozos_gcs(), blob.size
    ruta = os.path.join(ALMACEN_LOCAL_DIR, nombre_interno)
    if not os.path.isfile(ruta):
        return None

    def trozos_local():
        with open(ruta, "rb") as fh:
            while True:
                trozo = fh.read(tam_trozo)
                if not trozo:
                    break
                yield trozo

    return trozos_local(), os.path.getsize(ruta)


def leer_expediente_individual(nombre_interno):
    """Regresa los bytes de un archivo guardado (el Excel de un expediente,
    o el ZIP de sus documentos originales), o None si no existe (ya se
    borró, o el nombre no es válido)."""
    extensiones_validas = (".xlsx", ".zip")
    if (
        not nombre_interno
        or "/" in nombre_interno
        or ".." in nombre_interno
        or not nombre_interno.endswith(extensiones_validas)
    ):
        return None
    if GCS_BUCKET_EXPEDIENTES:
        bucket = _cliente_gcs().bucket(GCS_BUCKET_EXPEDIENTES)
        blob = bucket.blob(f"individuales/{nombre_interno}")
        if not blob.exists():
            return None
        return blob.download_as_bytes()
    ruta = os.path.join(ALMACEN_LOCAL_DIR, nombre_interno)
    if not os.path.isfile(ruta):
        return None
    with open(ruta, "rb") as fh:
        return fh.read()


# ---------------------------------------------------------------------------
# HTML compartido: estilos, barra de navegación y el JS de "subir con
# barra de progreso" que usan tanto /individual como /lote.
# ---------------------------------------------------------------------------
# Esto retoma el "look and feel" del sitio https://fpt.com.mx/ (morado de
# marca #592c82, morado oscuro #3c1053 en la barra superior, logo en blanco,
# tipografía Barlow Condensed en encabezados y Open Sans en el resto).
ESTILOS = """
  :root{--fpt-morado:#592c82;--fpt-morado-oscuro:#3c1053;}
  *{box-sizing:border-box;}
  body{font-family:"Open Sans",Arial,sans-serif;margin:0;color:#333333;background:#ffffff;}
  h1,h2{font-family:"Barlow Condensed","Arial Narrow",Arial,sans-serif;font-weight:700;color:var(--fpt-morado);}
  h1{font-size:1.9rem;margin-top:0;letter-spacing:.01em;}
  h2{font-size:1.35rem;margin-top:0;}
  a{color:var(--fpt-morado);}
  .contenido{max-width:760px;margin:0 auto;padding:30px 16px 40px;}
  .fpt-header{background:var(--fpt-morado-oscuro);display:flex;align-items:center;flex-wrap:wrap;gap:18px;padding:10px 20px;position:sticky;top:0;z-index:10;}
  .fpt-logo{display:flex;align-items:center;padding-right:18px;border-right:1px solid rgba(255,255,255,.25);}
  .fpt-logo img{display:block;height:40px;width:auto;}
  nav.tabs{display:flex;gap:2px;flex-wrap:wrap;}
  nav.tabs a{padding:10px 14px;text-decoration:none;color:#fff;font-weight:600;font-size:.82rem;text-transform:uppercase;letter-spacing:.03em;border-bottom:3px solid transparent;opacity:.85;}
  nav.tabs a.activo{opacity:1;border-bottom-color:#fff;}
  nav.tabs a:hover{opacity:1;}
  .campo{margin-bottom:14px;}
  label{display:block;font-weight:600;font-size:.85rem;margin-bottom:4px;color:#333;}
  input[type=text]{width:100%;padding:8px;border:1px solid #ccc;border-radius:6px;font-family:inherit;}
  input[type=text]:focus{outline:none;border-color:var(--fpt-morado);box-shadow:0 0 0 2px rgba(89,44,130,.15);}
  .doc{border:1px solid #e0e0e0;border-radius:8px;padding:10px 14px;margin-bottom:8px;}
  .doc.req{background:#f5f0fa;border-color:#d9c7ec;}
  .tag{font-size:.7rem;background:var(--fpt-morado);color:#fff;padding:2px 6px;border-radius:10px;margin-left:6px;}
  .oculto{display:none;}
  button{background:var(--fpt-morado);color:#fff;border:none;padding:12px 22px;border-radius:8px;font-size:1rem;font-weight:600;cursor:pointer;font-family:inherit;}
  button:hover:not(:disabled){background:var(--fpt-morado-oscuro);}
  button:disabled{opacity:.6;cursor:not-allowed;}
  #estado,#estadoLote{margin-top:14px;font-size:.9rem;font-weight:600;min-height:1.2em;white-space:pre-line;}
  #barraContenedor,#barraContenedorLote{margin-top:12px;display:none;}
  progress{width:100%;height:16px;border-radius:8px;overflow:hidden;}
  progress::-webkit-progress-bar{background:#ece4f3;border-radius:8px;}
  progress::-webkit-progress-value{background:var(--fpt-morado);border-radius:8px;transition:width .25s ease;}
  progress::-moz-progress-bar{background:var(--fpt-morado);border-radius:8px;}
  #barraTexto,#barraTextoLote{font-size:.8rem;color:#555;margin-top:4px;}
  .pista{background:#f5f0fa;border:1px solid #d9c7ec;border-radius:8px;padding:10px 14px;font-size:.82rem;margin-bottom:16px;line-height:1.5;color:#3c1053;}
  .pista code{background:#e4d7ef;padding:1px 5px;border-radius:4px;}
  .lote-fila{display:flex;gap:10px;align-items:center;border:1px solid #e0e0e0;border-radius:8px;padding:8px 12px;margin-bottom:8px;}
  .lote-fila .num{font-weight:600;font-size:.85rem;color:#555;width:22px;flex:none;}
  .lote-fila input[type=text]{flex:1 1 auto;min-width:0;}
  .lote-fila input[type=file]{flex:1 1 auto;min-width:0;font-size:.82rem;}
  #avisoTamanoLote,#avisoTamanoIndividual{display:none;background:#fff3cd;border:1px solid #ffe08a;color:#7a5b00;border-radius:8px;padding:10px 14px;font-size:.85rem;margin-bottom:12px;}
  .tarjeta{border:1px solid #e0e0e0;border-radius:10px;padding:16px 18px;margin-bottom:16px;}
  .tarjeta a.boton{display:inline-block;margin-top:10px;background:var(--fpt-morado);color:#fff;padding:9px 18px;border-radius:8px;text-decoration:none;font-size:.9rem;font-weight:600;}
  .tarjeta a.boton:hover{background:var(--fpt-morado-oscuro);}
  table.descargas{width:100%;border-collapse:collapse;margin-top:10px;font-size:.88rem;}
  table.descargas th,table.descargas td{text-align:left;padding:8px 10px;border-bottom:1px solid #e6e6e6;}
  table.descargas th{color:#555;font-size:.78rem;text-transform:uppercase;letter-spacing:.03em;}
  table.descargas a{font-weight:600;}
  .acciones-descarga{display:flex;flex-direction:column;gap:4px;}
  .acciones-descarga form{margin:0;}
  .acciones-descarga button{background:none;border:none;padding:0;color:var(--fpt-morado);text-decoration:underline;font-size:inherit;font-weight:400;cursor:pointer;}
  .acciones-descarga button:hover:not(:disabled){background:none;color:var(--fpt-morado-oscuro);}
  .vacio{color:#777;font-size:.9rem;padding:10px 0;}
  .buscador-descargas{display:flex;align-items:center;gap:12px;flex-wrap:wrap;margin-bottom:6px;}
  .buscador-descargas input[type=text]{flex:1 1 280px;width:auto;}
  .buscador-conteo{color:#555;font-size:.82rem;white-space:nowrap;}
  .aviso-info{background:#f5f0fa;border:1px solid #d9c7ec;border-radius:8px;padding:10px 14px;font-size:.85rem;margin-bottom:16px;color:#3c1053;}
"""

_ENLACES_NAV = [
    ("inicio", "/", "Inicio"),
    ("individual", "/individual", "Carga individual"),
    ("lote", "/lote", "Carga masiva"),
    ("descargas", "/descargas", "Documentos"),
]

# Logo oficial (versión blanca, pensada para fondo morado oscuro) tomado
# directamente de https://fpt.com.mx/ para mantener el mismo look and feel.
_LOGO_FPT_URL = "https://fpt.com.mx/img/fpt-logo-blanco.png"


def _nav(activo):
    piezas = []
    for clave, url, etiqueta in _ENLACES_NAV:
        clase = "activo" if clave == activo else ""
        piezas.append(f'<a href="{url}" class="{clase}">{etiqueta}</a>')
    return '<nav class="tabs">' + "".join(piezas) + "</nav>"


def _envolver_pagina(activo, titulo, cuerpo_html):
    """Junta el <head>/estilos/nav con el contenido propio de cada página.
    El resultado todavía puede tener sintaxis de Jinja (p.ej. {{ }} o {% %})
    heredada de cuerpo_html -eso se procesa después, al pasar el resultado
    de esta función a render_template_string()-."""
    return f"""
<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{titulo}</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Barlow+Condensed:wght@600;700&family=Open+Sans:wght@400;600;700&display=swap" rel="stylesheet">
<style>{ESTILOS}</style>
</head>
<body>
<header class="fpt-header">
  <a href="/" class="fpt-logo"><img src="{_LOGO_FPT_URL}" alt="Fitness Para Todos"></a>
  {_nav(activo)}
</header>
<main class="contenido">
{cuerpo_html}
</main>
</body>
</html>
"""


# El "núcleo" de JS (la función configurarFormularioConProgreso) es igual
# para /individual y /lote, así que se define una sola vez aquí y cada
# página solo agrega su propia llamada de configuración.
JS_NUCLEO = """
<script>
// Los formularios se mandan por fetch (en vez de un submit normal) para
// poder limpiarlos por completo -incluyendo los archivos ya seleccionados-
// justo después de terminar, y para poder mostrar una barra de progreso en
// vivo.
//
// El servidor va mandando el avance real (documento por documento, o
// candidato por candidato en la carga masiva) como un "stream" de eventos
// (Server-Sent Events) dentro de esta misma petición POST -no en peticiones
// aparte- para que, tanto en Render como en Cloud Run, el servidor siga
// teniendo CPU asignado mientras hace el OCR (si se regresara la respuesta
// de inmediato y el trabajo se hiciera "detrás" en otro lado, Cloud Run
// podría congelar el CPU del contenedor entre una consulta y otra).
//
// configurarFormularioConProgreso() cablea un formulario con su barra de
// progreso. opciones.descargar controla si al terminar se debe disparar la
// descarga del Excel en el navegador (carga masiva) o no (carga
// individual, donde el Excel solo se guarda en el servidor).
function configurarFormularioConProgreso(opciones) {
  var form = document.getElementById(opciones.formId);
  var boton = document.getElementById(opciones.botonId);
  var estado = document.getElementById(opciones.estadoId);
  var barraContenedor = document.getElementById(opciones.barraContenedorId);
  var barra = document.getElementById(opciones.barraId);
  var barraTexto = document.getElementById(opciones.barraTextoId);
  var textoBoton = boton.textContent;
  var yaTermino = false;
  var enCurso = false;

  // Avisa al servidor (queda en sus registros como "[cliente] ...") qué le
  // pasa a este candidato en su teléfono: cuándo empezó a enviar, si la
  // pestaña se fue a segundo plano a media subida, qué error se le mostró y
  // si vio el "Listo". Así, cuando alguien dice "yo ya lo subí", se puede
  // distinguir entre "nunca llegó al servidor" y "llegó y no se encontró".
  // Se usa sendBeacon porque sigue funcionando aunque la página se cierre o
  // la conexión esté fallando. Solo se manda el nombre que escribió, nunca el
  // correo ni el teléfono.
  function avisarServidor(texto) {
    try {
      var campoNombre = form.elements["nombre"];
      var nombreCand = ((campoNombre && campoNombre.value) || "").trim().slice(0, 80);
      var mensaje = "[" + (nombreCand || "sin nombre") + "] " + texto + " | " + navigator.userAgent;
      navigator.sendBeacon("/error_cliente", mensaje.slice(0, 600));
    } catch (e) { /* solo diagnóstico */ }
  }

  document.addEventListener("visibilitychange", function () {
    if (enCurso && !yaTermino && document.visibilityState === "hidden") {
      avisarServidor("la pestaña pasó a segundo plano durante la subida (pantalla bloqueada o cambio de app)");
    }
  });

  function terminar(mensaje, esError) {
    yaTermino = true;
    enCurso = false;
    if (esError) avisarServidor("ERROR mostrado al candidato: " + String(mensaje).slice(0, 240));
    estado.style.color = esError ? "#b3261e" : "#0f6b4c";
    estado.textContent = mensaje;
    barraContenedor.style.display = "none";
    boton.disabled = false;
    boton.textContent = textoBoton;
  }

  function base64ABlob(base64, tipoMime) {
    var texto = atob(base64);
    var numeros = new Array(texto.length);
    for (var i = 0; i < texto.length; i++) numeros[i] = texto.charCodeAt(i);
    return new Blob([new Uint8Array(numeros)], { type: tipoMime });
  }

  function manejarEvento(info) {
    if (info.tipo === "progreso") {
      barra.max = info.total || 1;
      barra.value = info.hecho || 0;
      var porcentaje = Math.round(100 * (info.hecho || 0) / (info.total || 1));
      var prefijo = info.candidato_total ? ("Candidato " + info.candidato_index + "/" + info.candidato_total + " (" + (info.candidato_actual || "") + ") — ") : "";
      barraTexto.textContent = porcentaje + "% - " + prefijo + (info.archivo_actual || "Procesando...");
    } else if (info.tipo === "listo") {
      barra.value = barra.max;
      barraTexto.textContent = "100%";
      if (opciones.descargar !== false && info.datos_base64) {
        var blob = base64ABlob(info.datos_base64, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
        var url = window.URL.createObjectURL(blob);
        var a = document.createElement("a");
        a.href = url;
        a.download = info.nombre_archivo || "expediente.xlsx";
        document.body.appendChild(a);
        a.click();
        a.remove();
        window.URL.revokeObjectURL(url);
      }

      avisarServidor("el candidato vio la confirmación" + (info.folio ? " (folio " + info.folio + ")" : ""));

      // Limpia todos los campos y archivos seleccionados para la siguiente carga.
      form.reset();
      terminar(info.mensaje || ("Listo: se descargó " + (info.nombre_archivo || "expediente.xlsx") + ". El formulario ya está limpio para la siguiente carga."), false);
    } else if (info.tipo === "error") {
      terminar("Ocurrió un error generando el expediente: " + (info.error || "error desconocido") + " (no se borró nada, puedes reintentar).", true);
    }
  }

  form.addEventListener("submit", function (ev) {
    ev.preventDefault();
    if (opciones.antesDeEnviar && !opciones.antesDeEnviar()) {
      return;
    }
    estado.style.color = "#0f6b4c";
    estado.textContent = opciones.mensajeInicial || "Procesando (puede tardar varios minutos)...";
    boton.disabled = true;
    boton.textContent = "Procesando...";
    barraContenedor.style.display = "block";
    barra.value = 0;
    barra.max = 1;
    barraTexto.textContent = "Subiendo archivos...";

    var datosOriginal = new FormData(form);
    var entradas = [];
    datosOriginal.forEach(function (v, k) { entradas.push([k, v]); });

    function esArchivo(v) {
      return v && typeof v === "object" && typeof v.size === "number" && v.name !== undefined;
    }
    var totalBytesSeleccion = 0;
    entradas.forEach(function (par) { if (esArchivo(par[1])) totalBytesSeleccion += par[1].size; });
    var mb = (totalBytesSeleccion / 1048576).toFixed(1);

    yaTermino = false;
    enCurso = true;
    var nArchivosSel = entradas.filter(function (par) { return esArchivo(par[1]) && par[1].size; }).length;
    avisarServidor("intento de envío iniciado; archivos=" + nArchivosSel + "; tamaño=" + mb + "MB");

    function esperar(ms) { return new Promise(function (ok) { setTimeout(ok, ms); }); }

    function mensajeIlegible(nombres) {
      return "No se pudo leer este archivo en tu dispositivo: " + nombres.join(", ") +
        ". Suele pasar cuando está en Drive, WhatsApp u otra nube y no se ha descargado, o cuando se movió o se borró. " +
        "Descárgalo primero a tu teléfono (carpeta Descargas), quita el archivo del formulario, vuelve a seleccionarlo e inténtalo de nuevo.";
    }

    // Modo normal (carga masiva): todos los archivos en una sola petición.
    // Antes de subir, cada archivo se copia a la memoria del navegador. En
    // celulares (sobre todo Android), un archivo elegido desde Drive, WhatsApp,
    // Descargas en la nube, etc. puede moverse, cambiar o no estar realmente
    // descargado; en ese caso el navegador cancela la subida con un "Failed to
    // fetch" aunque la red esté perfecta, y el reintento falla igual. Con la
    // copia en memoria eso ya no puede pasar, y si un archivo no se puede leer
    // se avisa cuál es (en vez de culpar a la conexión).
    function prepararEnUnaPeticion() {
      var ilegibles = [];
      var copias = entradas.map(function (par) {
        var v = par[1];
        if (esArchivo(v) && v.size && typeof v.arrayBuffer === "function") {
          return v.arrayBuffer().then(
            function (buf) { return new Blob([buf], { type: v.type || "application/pdf" }); },
            function () { ilegibles.push(v.name || par[0]); return null; }
          );
        }
        return Promise.resolve(v);
      });
      return Promise.all(copias).then(function (valores) {
        if (ilegibles.length) return { error: mensajeIlegible(ilegibles) };
        var datos = new FormData();
        entradas.forEach(function (par, i) {
          var v = valores[i];
          if (esArchivo(par[1]) && v !== par[1] && v) datos.append(par[0], v, par[1].name);
          else datos.append(par[0], v);
        });
        return { datos: datos };
      });
    }

    // Modo "por partes" (carga individual): cada PDF se sube en su propia
    // petición a /subir_parte y al final /validar solo recibe los datos del
    // formulario y un código de la subida. Así el límite de 32 MB de la
    // plataforma aplica a cada archivo por separado y no a la suma, y cada
    // petición es más corta (más estable en celulares).
    function nuevoToken() {
      var a = new Uint8Array(16);
      (window.crypto || window.msCrypto).getRandomValues(a);
      return Array.prototype.map.call(a, function (b) { return ("0" + b.toString(16)).slice(-2); }).join("");
    }

    function subirUnaParte(token, orden, campo, blob, nombre, intento) {
      var fd = new FormData();
      fd.append("token", token);
      fd.append("campo", campo);
      fd.append("orden", String(orden));
      fd.append("archivo", blob, nombre);
      return fetch("/subir_parte", { method: "POST", body: fd }).then(function (resp) {
        if (resp.ok) return;
        if (resp.status >= 500 && intento < 3) {
          return esperar(2000 * intento).then(function () { return subirUnaParte(token, orden, campo, blob, nombre, intento + 1); });
        }
        return resp.text().then(function (txt) {
          throw new Error("El servidor no aceptó el archivo " + nombre + " (" + resp.status + "): " + (txt || "").slice(0, 200));
        });
      }, function (err) {
        if (intento < 3) {
          barraTexto.textContent = "Se cortó la conexión, reintentando con " + nombre + "...";
          return esperar(2000 * intento).then(function () { return subirUnaParte(token, orden, campo, blob, nombre, intento + 1); });
        }
        throw err;
      });
    }

    function prepararPorPartes() {
      var token = nuevoToken();
      var archivos = [];
      var datos = new FormData();
      entradas.forEach(function (par) {
        if (esArchivo(par[1])) {
          if (par[1].size) archivos.push(par);
        } else {
          datos.append(par[0], par[1]);
        }
      });
      var total = archivos.length;
      barra.max = total + 1;
      barra.value = 0;
      var cadena = Promise.resolve();
      archivos.forEach(function (par, idx) {
        cadena = cadena.then(function () {
          var v = par[1];
          barraTexto.textContent = "Subiendo archivo " + (idx + 1) + " de " + total + ": " + v.name;
          var leer = (typeof v.arrayBuffer === "function")
            ? v.arrayBuffer().then(function (buf) { return new Blob([buf], { type: v.type || "application/pdf" }); })
            : Promise.resolve(v);
          return leer.then(function (blob) {
            return subirUnaParte(token, idx, par[0], blob, v.name, 1);
          }, function (errLectura) {
            if (errLectura && errLectura.name === "TypeError") throw errLectura;
            var e = new Error(mensajeIlegible([v.name]));
            e.esLectura = true;
            throw e;
          }).then(function () { barra.value = idx + 1; });
        });
      });
      return cadena.then(function () {
        datos.append("token_subida", token);
        datos.append("n_archivos", String(total));
        return { datos: datos };
      });
    }

    var prepararDatos = opciones.subidaPorPartes ? prepararPorPartes : prepararEnUnaPeticion;

    prepararDatos().then(function (preparado) {
    if (preparado.error) {
      terminar(preparado.error, true);
      return;
    }
    var datos = preparado.datos;

    // Si la conexión se cae ANTES de que el servidor responda (típico en
    // celulares con señal débil o pantalla que se bloquea), se reintenta una
    // sola vez sola; el servidor aún no había empezado a procesar nada.
    function enviar(intento) {
      return fetch(form.getAttribute("action"), { method: "POST", body: datos })
        .catch(function (err) {
          if (intento < 2 && err && err.name !== "AbortError") {
            barraTexto.textContent = "Se cortó la conexión, reintentando...";
            return new Promise(function (ok) { setTimeout(ok, 3000); })
              .then(function () { return enviar(intento + 1); });
          }
          throw err;
        });
    }

    enviar(1)
      .then(function (resp) {
        if (!resp.ok) {
          // Un 413 lo regresa la plataforma (Cloud Run/GFE) ANTES de que la
          // petición llegue al código de esta app -por eso el cuerpo es una
          // página HTML genérica de error, no algo que este servidor pueda
          // controlar-. Se detecta por status y se muestra un mensaje claro
          // en español en vez de volcar ese HTML crudo en pantalla (el
          // aviso de antesDeEnviar ya debería prevenir la mayoría de estos
          // casos, pero esto cubre lo que se le escape, como archivos
          // agregados después de la validación o navegadores que no
          // corrieron ese chequeo).
          if (resp.status === 413) {
            throw new Error(
              "Los documentos que subiste pesan demasiado para una sola petición " +
              "(límite de la plataforma: ~32 MB). Reduce el tamaño de los PDF más " +
              "pesados (vuelve a escanearlos a menor resolución o comprímelos) e " +
              "inténtalo de nuevo."
            );
          }
          return resp.text().then(function (txt) {
            throw new Error(txt || ("Error del servidor (" + resp.status + ")"));
          });
        }
        if (!resp.body || !resp.body.getReader) {
          // Navegador viejo sin soporte de streams: al menos no se rompe,
          // aunque no se vea el avance en tiempo real.
          return resp.text().then(function () {
            throw new Error("Tu navegador no soporta ver el avance en vivo; actualízalo o inténtalo desde otro navegador.");
          });
        }

        var lector = resp.body.getReader();
        var decodificador = new TextDecoder("utf-8");
        var buffer = "";

        function procesaBuffer() {
          var bloques = buffer.split("\\n\\n");
          buffer = bloques.pop();
          bloques.forEach(function (bloque) {
            bloque.split("\\n").forEach(function (linea) {
              linea = linea.trim();
              if (linea.indexOf("data:") !== 0) return;
              var jsonTexto = linea.slice(5).trim();
              if (!jsonTexto) return;
              var info;
              try {
                info = JSON.parse(jsonTexto);
              } catch (e) {
                return;
              }
              manejarEvento(info);
            });
          });
        }

        function leer() {
          return lector.read().then(function (resultado) {
            if (resultado.done) {
              buffer += decodificador.decode();
              procesaBuffer();
              return;
            }
            buffer += decodificador.decode(resultado.value, { stream: true });
            procesaBuffer();
            return leer();
          });
        }

        return leer();
      })
      .then(function () {
        if (!yaTermino) {
          terminar("El servidor cerró la conexión sin terminar el proceso. Verifica los documentos e inténtalo de nuevo.", true);
        }
      })
      .catch(function (err) {
        var red = (err && (err.name === "TypeError" || /failed to fetch|load failed|network/i.test(err.message || "")));
        if (red) {
          try {
            var info = "tamaño=" + mb + "MB; error=" + (err && err.name) + ": " + (err && err.message) + "; " + navigator.userAgent;
            navigator.sendBeacon("/error_cliente", info.slice(0, 600));
          } catch (e2) { /* solo diagnóstico */ }
          terminar("Se perdió la conexión con el servidor (se intentó dos veces; " + mb + " MB en total). " +
            "No se borró nada: conéctate a una red estable (mejor WiFi), mantén la pantalla encendida y la pestaña abierta, e inténtalo de nuevo. " +
            "Si sigue pasando, prueba desde otro navegador o desde una computadora, o avisa a Jair indicando el tamaño de tus archivos.", true);
        } else {
          terminar("Ocurrió un error: " + err.message + " (no se borró nada, puedes reintentar).", true);
        }
      });
    }).catch(function (err) {
      // Falló la subida de alguno de los archivos (modo por partes) o su lectura.
      if (err && err.esLectura) {
        terminar(err.message, true);
        return;
      }
      var red = (err && (err.name === "TypeError" || /failed to fetch|load failed|network/i.test(err.message || "")));
      if (red) {
        try {
          var info2 = "subida por partes; tamaño=" + mb + "MB; error=" + (err && err.name) + ": " + (err && err.message) + "; " + navigator.userAgent;
          navigator.sendBeacon("/error_cliente", info2.slice(0, 600));
        } catch (e3) { /* solo diagnóstico */ }
        terminar("Se perdió la conexión mientras se subían los archivos (se reintentó varias veces; " + mb + " MB en total). " +
          "No se borró nada: conéctate a una red estable (mejor WiFi), mantén la pantalla encendida y la pestaña abierta, e inténtalo de nuevo.", true);
      } else {
        terminar("Ocurrió un error subiendo los archivos: " + (err && err.message) + " (no se borró nada, puedes reintentar).", true);
      }
    });
  });
}
</script>
"""


# ---------------------------------------------------------------------------
# Página de inicio (/) — solo instrucciones, sin usuario ni contraseña.
# ---------------------------------------------------------------------------
CONTENIDO_INICIO = """
<h1>Validador de Expediente — Fitness Para Todos</h1>
<p>Esta herramienta revisa que el expediente de un candidato esté completo:
lee los documentos en PDF (incluso escaneados, usando OCR) y genera un
Excel con el resultado.</p>

<div class="tarjeta">
  <h2>1. Carga individual (para el candidato)</h2>
  <p>El candidato sube sus documentos uno por uno (CV, INE, comprobante de
  domicilio, etc.) junto con su nombre, RFC y CURP. <strong>No se necesita
  usuario ni contraseña.</strong></p>
  <p>Al terminar, el Excel del expediente se guarda automáticamente — el
  candidato NO lo descarga. El equipo de reclutamiento lo descarga después
  desde <strong>Documentos</strong>. El formulario queda listo de inmediato
  para el siguiente candidato.</p>
  <a class="boton" href="/individual">Ir a carga individual</a>
</div>

<div class="tarjeta">
  <h2>2. Carga masiva por ZIP (equipo de reclutamiento)</h2>
  <p>Permite subir hasta <strong>10 candidatos a la vez</strong>: un archivo
  ZIP por candidato, con sus documentos en PDF adentro nombrados según la
  convención (cv.pdf, ine.pdf, comprobante_domicilio.pdf, etc. — se explica
  con más detalle en esa página). <strong>Requiere iniciar sesión.</strong></p>
  <p>Al terminar se descarga de inmediato un solo Excel con una hoja por
  cada candidato del lote, y además se guarda una copia en
  <strong>Documentos</strong> (catalogada como "Candidatos varios") por si
  se necesita volver a bajarlo después.</p>
  <a class="boton" href="/lote">Ir a carga masiva</a>
</div>

<div class="tarjeta">
  <h2>3. Documentos (equipo de reclutamiento)</h2>
  <p>Aquí se descargan los expedientes en Excel generados por la
  <strong>carga individual</strong> de los candidatos, además de los Excel
  consolidados de la <strong>carga masiva</strong> (catalogados como
  "Candidatos varios"). <strong>Requiere iniciar sesión.</strong></p>
  <p>Los archivos se eliminan automáticamente 30 días después de haberse
  generado.</p>
  <a class="boton" href="/descargas">Ir a documentos</a>
</div>
"""


# ---------------------------------------------------------------------------
# Carga individual (/individual, /validar) — sin usuario ni contraseña.
# ---------------------------------------------------------------------------
CONTENIDO_INDIVIDUAL = """
<h1>Carga individual de documentos</h1>
<div class="aviso-info">
  Sube tus documentos en PDF (o como foto/captura en JPG o PNG, que se
  convierte sola a PDF). Al terminar, tu expediente queda guardado para que
  el equipo de reclutamiento lo revise — no se descarga nada en este paso.
  Cuando termine, verás un <strong>folio</strong> y la lista de lo que
  recibimos: toma captura de esa pantalla por si necesitas confirmar tu envío.
</div>
<div id="avisoTamanoIndividual"></div>
<form method="post" action="/validar" enctype="multipart/form-data" id="formValidador">
  <div class="campo">
    <label>Nombre completo del candidato</label>
    <input type="text" name="nombre" required>
  </div>
  <div class="campo">
    <label>E-mail</label>
    <input type="email" name="email" required>
  </div>
  <div class="campo">
    <label>Nacionalidad</label>
    <input type="text" name="nacionalidad" required>
  </div>
  <div class="campo">
    <label>Estado Civil</label>
    <input type="text" name="estado_civil" required>
  </div>
  <div class="campo">
    <label>No. Teléfono</label>
    <input type="tel" name="telefono" required>
  </div>
  {% for campo, etiqueta, obligatorio in documentos %}
  <div class="doc {{ 'req' if obligatorio else '' }}">
    <label>{{ etiqueta }} {% if not obligatorio %}<span class="tag">Opcional</span>{% endif %}</label>
    <input type="file" name="{{ campo }}" accept="application/pdf,image/*">
  </div>
  {% endfor %}
  <!-- "Otros documentos adicionales" oculto a petición del equipo de FPT
       (2026-08-05). El campo sigue existiendo en el formulario -por si se
       vuelve a necesitar solo hace falta quitar la clase "oculto"-, pero no
       se manda nada en este campo mientras esté oculto porque no hay forma
       de seleccionar archivos. -->
  <div class="campo oculto">
    <label>Otros documentos adicionales (puedes seleccionar varios)</label>
    <input type="file" name="otros" multiple accept="application/pdf,image/*">
  </div>
  <button type="submit" id="btnSubmit">Enviar documentos</button>
  <div id="estado"></div>
  <div id="barraContenedor">
    <progress id="barra" value="0" max="1"></progress>
    <div id="barraTexto"></div>
  </div>
</form>
""" + JS_NUCLEO + """
<script>
// Límites de la carga individual. Cada PDF se sube en su propia petición
// (ver subidaPorPartes), y la plataforma (Cloud Run/GFE) limita CADA petición
// a 32 MiB fijos; por eso el tope es POR ARCHIVO (28 MB deja margen para la
// sobrecarga de multipart/form-data) y ya no por la suma. El tope total
// (150 MB) solo evita subidas absurdas desde un celular.
var LIMITE_TAMANO_ARCHIVO_BYTES = 28 * 1024 * 1024;
var LIMITE_TAMANO_TOTAL_BYTES = 150 * 1024 * 1024;

configurarFormularioConProgreso({
  formId: "formValidador",
  botonId: "btnSubmit",
  estadoId: "estado",
  barraContenedorId: "barraContenedor",
  barraId: "barra",
  barraTextoId: "barraTexto",
  mensajeInicial: "Procesando documentos (puede tardar uno o dos minutos)...",
  descargar: false,
  subidaPorPartes: true,
  antesDeEnviar: function () {
    var aviso = document.getElementById("avisoTamanoIndividual");
    var form = document.getElementById("formValidador");
    var total = 0;
    var archivos = [];
    form.querySelectorAll('input[type="file"]').forEach(function (input) {
      for (var i = 0; i < input.files.length; i++) {
        var f = input.files[i];
        total += f.size;
        archivos.push(f);
      }
    });
    // Se ordenan de mayor a menor para señalar cuáles conviene comprimir
    // primero (normalmente son los documentos escaneados a mucha
    // resolución, como la CSF o el comprobante de domicilio).
    archivos.sort(function (a, b) { return b.size - a.size; });
    function mb(n) { return (n / (1024 * 1024)).toFixed(1) + " MB"; }
    if (archivos.length && archivos[0].size > LIMITE_TAMANO_ARCHIVO_BYTES) {
      var grandes = archivos.filter(function (f) { return f.size > LIMITE_TAMANO_ARCHIVO_BYTES; })
        .map(function (f) { return f.name + " (" + mb(f.size) + ")"; }).join(", ");
      aviso.style.display = "block";
      aviso.textContent = "Cada archivo puede pesar hasta 28 MB, y este pasa del límite: " + grandes +
        ". Vuelve a escanearlo a menor resolución (o comprímelo) y vuelve a intentar.";
      return false;
    }
    if (total > LIMITE_TAMANO_TOTAL_BYTES) {
      aviso.style.display = "block";
      aviso.textContent = "Los documentos seleccionados suman " + mb(total) + " y el máximo por expediente es de 150 MB. " +
        "Los más pesados son: " + archivos.slice(0, 3).map(function (f) { return f.name + " (" + mb(f.size) + ")"; }).join(", ") +
        ". Reduce el tamaño de esos PDF y vuelve a intentar.";
      return false;
    }
    aviso.style.display = "none";
    return true;
  },
});
</script>
"""


# ---------------------------------------------------------------------------
# Carga masiva por ZIP (/lote, /validar_lote) — requiere iniciar sesión.
# ---------------------------------------------------------------------------
CONTENIDO_LOTE = """
<h1>Carga masiva por ZIP (hasta 10 candidatos)</h1>
<div class="pista">
  Sube <strong>un archivo ZIP por candidato</strong>, con los PDFs de ese candidato
  adentro. El sistema identifica cada documento por el <strong>nombre del archivo</strong>
  dentro del ZIP (no hace falta acomodarlos en campos separados). Nombra los PDFs
  así (mayúsculas/minúsculas y guiones no importan):
  <br><br>
  {% for campo, etiqueta, obligatorio in documentos %}<code>{{ campo }}.pdf</code>{% if not loop.last %}, {% endif %}{% endfor %},
  y cualquier otro documento con el nombre que quieras (se reporta como "otros" o se
  intenta reconocer por su contenido).
  <br><br>
  Límite: 10 candidatos por tanda y <strong>~28&nbsp;MB en total</strong> entre todos los
  ZIP juntos (límite de la plataforma) — si pesan más, sube los candidatos en 2 tandas.
  <br><br>
  El Excel consolidado se descarga de inmediato aquí, y además se guarda una copia en
  <strong>Documentos</strong> (catalogada como "Candidatos varios") por si alguien necesita
  volver a bajarlo después.
</div>
<div id="avisoTamanoLote"></div>
<form method="post" action="/validar_lote" enctype="multipart/form-data" id="formLote">
  <div class="campo">
    <label>Nombre del reclutador</label>
    <input type="text" name="reclutador" required>
  </div>
  {% for i in range(1, 11) %}
  <div class="lote-fila">
    <div class="num">{{ i }}.</div>
    <input type="text" name="nombre_{{ i }}" placeholder="Nombre completo del candidato {{ i }}">
    <input type="file" name="zip_{{ i }}" accept=".zip,application/zip">
  </div>
  {% endfor %}
  <button type="submit" id="btnSubmitLote">Procesar candidatos (ZIP)</button>
  <div id="estadoLote"></div>
  <div id="barraContenedorLote">
    <progress id="barraLote" value="0" max="1"></progress>
    <div id="barraTextoLote"></div>
  </div>
</form>
""" + JS_NUCLEO + """
<script>
// Límite de la plataforma (Cloud Run) para el tamaño de una sola petición
// HTTP: ~32 MiB. Se deja un margen (28 MB) para los demás campos del
// formulario y la sobrecarga propia de multipart/form-data. Si se detecta
// que la suma de los ZIP seleccionados pasa de ese margen, se avisa ANTES
// de mandar la petición -así el usuario no espera para nada a que falle-.
var LIMITE_TAMANO_LOTE_BYTES = 28 * 1024 * 1024;

configurarFormularioConProgreso({
  formId: "formLote",
  botonId: "btnSubmitLote",
  estadoId: "estadoLote",
  barraContenedorId: "barraContenedorLote",
  barraId: "barraLote",
  barraTextoId: "barraTextoLote",
  mensajeInicial: "Procesando candidatos (puede tardar varios minutos con 10 candidatos)...",
  antesDeEnviar: function () {
    var aviso = document.getElementById("avisoTamanoLote");
    var formLote = document.getElementById("formLote");
    var total = 0;
    var hayAlgunArchivo = false;
    for (var i = 1; i <= 10; i++) {
      var input = formLote.querySelector('input[name="zip_' + i + '"]');
      if (input && input.files && input.files[0]) {
        hayAlgunArchivo = true;
        total += input.files[0].size;
      }
    }
    if (!hayAlgunArchivo) {
      aviso.style.display = "block";
      aviso.textContent = "Llena al menos una fila con nombre y archivo ZIP.";
      return false;
    }
    if (total > LIMITE_TAMANO_LOTE_BYTES) {
      aviso.style.display = "block";
      aviso.textContent = "Los ZIP seleccionados suman " + (total / (1024 * 1024)).toFixed(1) +
        " MB, y el límite de la plataforma es de aproximadamente 28 MB por tanda. " +
        "Quita algún candidato de esta tanda y súbelo en una tanda aparte.";
      return false;
    }
    aviso.style.display = "none";
    return true;
  },
});
</script>
"""


# ---------------------------------------------------------------------------
# Documentos (/descargas) — requiere iniciar sesión.
# ---------------------------------------------------------------------------
CONTENIDO_DESCARGAS = """
<h1>Documentos — expedientes guardados</h1>
<div class="aviso-info">
  Aquí se descargan los expedientes en Excel generados por la <strong>carga
  individual</strong> de candidatos -con opción de bajar también, en un solo
  ZIP, los documentos originales que subió ese candidato-, más los Excel
  consolidados de la <strong>carga masiva</strong> (catalogados como
  "Candidatos varios", con el nombre de quien subió la tanda). Se eliminan
  automáticamente 30 días después de haberse generado.
</div>
{% if archivos %}
<div class="buscador-descargas">
  <input type="text" id="buscador" placeholder="Buscar por nombre, apellido, folio, reclutador o fecha (ej. diego rivera)"
         autocomplete="off" aria-label="Buscar expediente">
  <span id="buscador-conteo" class="buscador-conteo"></span>
</div>
{% endif %}
<table class="descargas">
  <thead><tr><th>Candidato</th><th>Reclutador</th><th>Folio</th><th>Generado</th><th></th></tr></thead>
  <tbody>
  {% for archivo in archivos %}
    <tr class="fila-expediente">
      <td>{{ archivo.candidato }}</td>
      <td>{{ archivo.reclutador or "—" }}</td>
      <td>{{ archivo.folio or "—" }}</td>
      <td>{{ archivo.fecha_texto }}</td>
      <td>
        <div class="acciones-descarga">
          <a href="/descargas/archivo/{{ archivo.nombre_interno }}">Descarga reporte</a>
          {% if archivo.zip_disponible %}
            <a href="/descargas/archivo/{{ archivo.zip_disponible }}">Descargar documentos</a>
            <form method="post" action="/descargas/reprocesar/{{ archivo.nombre_interno }}"
                  onsubmit="return confirm('¿Volver a leer los documentos de este expediente y reemplazar su reporte? Puede tardar un minuto.');">
              <button type="submit">Reprocesar</button>
            </form>
          {% endif %}
        </div>
      </td>
    </tr>
  {% else %}
    <tr><td colspan="5" class="vacio">Todavía no hay expedientes guardados.</td></tr>
  {% endfor %}
    <tr id="sin-resultados" style="display:none"><td colspan="5" class="vacio">Ningún expediente coincide con la búsqueda.</td></tr>
  </tbody>
</table>
<script>
(function () {
  var caja = document.getElementById("buscador");
  if (!caja) return;
  var conteo = document.getElementById("buscador-conteo");
  var sinResultados = document.getElementById("sin-resultados");
  var filas = Array.prototype.slice.call(document.querySelectorAll("tr.fila-expediente"));

  // Minúsculas y sin acentos (López = lopez), para que se encuentre igual
  // sin importar cómo se escribió el nombre.
  function normalizar(texto) {
    return (texto || "").toLowerCase().normalize("NFD").replace(/[\\u0300-\\u036f]/g, "");
  }

  // Texto buscable de cada fila: candidato, reclutador, folio y fecha (se
  // excluye la columna de enlaces de descarga).
  var textos = filas.map(function (fila) {
    var celdas = fila.querySelectorAll("td");
    var partes = [];
    for (var i = 0; i < celdas.length - 1; i++) partes.push(celdas[i].textContent);
    return normalizar(partes.join(" "));
  });

  function filtrar() {
    // Cada palabra escrita debe aparecer en algún lugar de la fila, en
    // cualquier orden: "diego rivera" encuentra "Rivera López Diego Joshua".
    var palabras = normalizar(caja.value).split(/\\s+/).filter(Boolean);
    var visibles = 0;
    filas.forEach(function (fila, i) {
      var coincide = palabras.every(function (p) { return textos[i].indexOf(p) !== -1; });
      fila.style.display = coincide ? "" : "none";
      if (coincide) visibles++;
    });
    sinResultados.style.display = (visibles === 0 && filas.length > 0) ? "" : "none";
    conteo.textContent = palabras.length
      ? visibles + " de " + filas.length + " expedientes"
      : filas.length + " expedientes";
  }

  caja.addEventListener("input", filtrar);
  filtrar();
})();
</script>
"""


@app.route("/", methods=["GET"])
def inicio():
    return render_template_string(_envolver_pagina("inicio", "Validador de Expediente — Fitness Para Todos", CONTENIDO_INICIO))


@app.route("/individual", methods=["GET"])
def formulario_individual():
    return render_template_string(
        _envolver_pagina("individual", "Carga individual — Validador de Expediente", CONTENIDO_INDIVIDUAL),
        documentos=CAMPOS_DOCUMENTOS,
    )


@app.route("/lote", methods=["GET"])
@requiere_login
def formulario_lote():
    return render_template_string(
        _envolver_pagina("lote", "Carga masiva — Validador de Expediente", CONTENIDO_LOTE),
        documentos=CAMPOS_DOCUMENTOS,
    )


@app.route("/descargas", methods=["GET"])
@requiere_login
def descargas():
    archivos = listar_expedientes_individuales()
    for item in archivos:
        fecha = _a_hora_cdmx(item.get("fecha"))
        item["fecha_texto"] = fecha.strftime("%d/%m/%Y %H:%M") if hasattr(fecha, "strftime") else str(fecha)
    return render_template_string(
        _envolver_pagina("descargas", "Documentos — Validador de Expediente", CONTENIDO_DESCARGAS),
        archivos=archivos,
    )


@app.route("/descargas/archivo/<nombre_interno>", methods=["GET"])
@requiere_login
def descargar_archivo(nombre_interno):
    abierto = abrir_expediente_individual(nombre_interno)
    if abierto is None:
        return "Archivo no encontrado (puede que ya se haya eliminado automáticamente después de 30 días).", 404
    trozos, _tamano = abierto
    if nombre_interno.endswith(".zip"):
        mimetype = "application/zip"
    else:
        mimetype = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    # Se manda por trozos y SIN Content-Length a propósito: Cloud Run rechaza
    # (500) las respuestas de más de 32 MiB con tamaño fijo, pero acepta las
    # que van por trozos.
    return Response(
        stream_with_context(trozos),
        mimetype=mimetype,
        headers={"Content-Disposition": f'attachment; filename="{nombre_interno}"'},
    )


def _datos_candidato_de_excel(ruta_xlsx, nombre_por_defecto):
    """Recupera los datos que el candidato escribió en el formulario (e-mail,
    nacionalidad, estado civil, teléfono) leyéndolos del encabezado del Excel
    de su expediente, que es donde se guardan (no se guardan aparte)."""
    candidato = {"nombre": nombre_por_defecto, "rfc": "", "curp": "", "email": "",
                 "nacionalidad": "", "estado_civil": "", "telefono": ""}
    try:
        import openpyxl
        wb = openpyxl.load_workbook(ruta_xlsx, read_only=True, data_only=True)
        for ws in wb.worksheets:
            for (texto,) in ws.iter_rows(min_row=1, max_row=8, max_col=1, values_only=True):
                if not isinstance(texto, str):
                    continue
                if texto.startswith("Candidato: "):
                    candidato["nombre"] = texto[len("Candidato: "):].strip() or nombre_por_defecto
                m = re.match(r"E-mail: (.*?)\s{2,}Nacionalidad: (.*?)\s{2,}Estado civil: (.*?)\s{2,}Teléfono: (.*)$", texto)
                if m:
                    for clave, valor in zip(("email", "nacionalidad", "estado_civil", "telefono"), m.groups()):
                        valor = valor.strip()
                        candidato[clave] = "" if valor in ("", "—") else valor
                    wb.close()
                    return candidato
        wb.close()
    except Exception as e:
        print(f"[reprocesar] no se pudieron leer los datos del Excel anterior: {e}", file=sys.stderr, flush=True)
    return candidato


def reprocesar_expediente(nombre_interno):
    """Vuelve a leer los documentos originales guardados en el ZIP de un
    expediente (fotos o PDF tal como los subió el candidato), los valida con
    el código actual y REEMPLAZA el Excel del expediente conservando su mismo
    nombre interno (y por lo tanto su folio). Sirve cuando un expediente se
    procesó mal (por ejemplo, capturas de pantalla que antes no se podían
    leer) y no se quiere pedirle al candidato que lo suba otra vez. El Excel
    anterior se respalda en el bucket (carpeta 'respaldo_reprocesos/'). Regresa
    un dict con el resumen. Lanza ValueError con un mensaje legible si no se
    puede."""
    if not nombre_interno or not nombre_interno.endswith(".xlsx"):
        raise ValueError("Nombre de expediente no válido.")
    datos_xlsx = leer_expediente_individual(nombre_interno)
    if datos_xlsx is None:
        raise ValueError("No se encontró el expediente (puede que ya se haya eliminado).")
    datos_zip = leer_expediente_individual(nombre_interno[: -len(".xlsx")] + ".zip")
    if datos_zip is None:
        raise ValueError("Este expediente no tiene ZIP de documentos originales; no hay nada que reprocesar.")

    tmp = tempfile.mkdtemp(prefix="reproceso_")
    try:
        ruta_anterior = os.path.join(tmp, "anterior.xlsx")
        with open(ruta_anterior, "wb") as fh:
            fh.write(datos_xlsx)
        candidato = _datos_candidato_de_excel(ruta_anterior, nombre_interno)
        nombre = candidato["nombre"]

        carpeta = os.path.join(tmp, "docs")
        os.makedirs(carpeta)
        ruta_zip = os.path.join(tmp, "originales.zip")
        with open(ruta_zip, "wb") as fh:
            fh.write(datos_zip)
        rutas = []
        with zipfile.ZipFile(ruta_zip) as zf:
            infos = [i for i in zf.infolist() if not i.is_dir()]
            if sum(i.file_size for i in infos) > 300 * 1024 * 1024:
                raise ValueError("El ZIP es demasiado grande para reprocesarlo aquí.")
            for info in infos:
                base = _nombre_pdf_seguro(info.filename)
                if not base:
                    continue
                destino = os.path.join(carpeta, base)
                raiz, ext = os.path.splitext(destino)
                n = 2
                while os.path.exists(destino):
                    destino = f"{raiz}_{n}{ext}"
                    n += 1
                with zf.open(info) as origen, open(destino, "wb") as salida_doc:
                    shutil.copyfileobj(origen, salida_doc)
                rutas.append(destino)
        if not rutas:
            raise ValueError("El ZIP de este expediente está vacío.")

        rutas, originales_por_ruta, convertidas, sin_convertir = _convertir_imagenes_a_pdf(rutas, {})
        filas, procesados = [], []
        for ruta in rutas:
            try:
                fila = ve.procesar_documento(ruta, nombre, categoria_forzada=None)
            except Exception as e:
                fila = {"archivo": os.path.basename(ruta), "categoria_clave": "ERROR",
                        "categoria": "Error al procesar", "num_paginas": 0, "uso_ocr": False,
                        "legible": False, "texto_muestra": "", "nombre_coincide": None,
                        "detalle": f"Error: {e}"}
            if fila.get("categoria_clave") != ve.ACTA_IGNORADA:
                filas.append(fila)
                procesados.append((ruta, fila))
        checklist, extra = ve.construir_reporte(candidato, filas)
        ruta_nuevo = os.path.join(tmp, "expediente.xlsx")
        ve.generar_excel(candidato, filas, checklist, extra, ruta_nuevo)
        tam_nuevo = os.path.getsize(ruta_nuevo)

        # Respaldo del Excel anterior (solo en el bucket) y reemplazo verificado.
        if GCS_BUCKET_EXPEDIENTES:
            try:
                marca = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
                _cliente_gcs().bucket(GCS_BUCKET_EXPEDIENTES).blob(
                    f"respaldo_reprocesos/{marca}_{nombre_interno}"
                ).upload_from_filename(ruta_anterior, content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            except Exception as e:
                print(f"[reprocesar] AVISO: no se pudo respaldar el Excel anterior: {e}", file=sys.stderr, flush=True)
        _guardar_archivo_individual(
            ruta_nuevo, nombre_interno, nombre,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        if not verificar_guardado(nombre_interno, tam_nuevo):
            raise ValueError("No se pudo verificar el nuevo reporte en el almacén; el reporte anterior sigue como estaba o está en el respaldo.")

        documentos = []
        for ruta, fila in procesados:
            documentos.append({
                "archivo": os.path.basename(originales_por_ruta.get(ruta, ruta)),
                "categoria": fila.get("categoria") or "—",
                "legible": bool(fila.get("legible")),
            })
        faltantes = [item["categoria"] for item in checklist if item.get("obligatorio") and not item.get("recibido")]
        print(f"[reprocesar] '{nombre}' ({nombre_interno}): {len(documentos)} documento(s), "
              f"{sum(1 for d in documentos if d['legible'])} legible(s), faltan {len(faltantes)}",
              file=sys.stderr, flush=True)
        return {"nombre": nombre, "folio": folio_de_expediente(nombre_interno),
                "documentos": documentos, "faltantes": faltantes,
                "sin_convertir": sin_convertir}
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


CONTENIDO_REPROCESO = """
<h1>Reprocesar expediente</h1>
{% if error %}
  <div class="aviso-info" style="background:#fdecea;border-color:#f5c2be;color:#8a1c14;">{{ error }}</div>
{% else %}
  <div class="aviso-info">Listo: se volvieron a leer los documentos de <strong>{{ r.nombre }}</strong>
  y el reporte fue reemplazado (folio {{ r.folio or "—" }}).</div>
  <p><strong>Documentos leídos ({{ r.documentos|length }}):</strong></p>
  <ul>
  {% for d in r.documentos %}
    <li>{{ d.categoria }} — {{ d.archivo }}{% if not d.legible %} <em>(no se pudo leer)</em>{% endif %}</li>
  {% endfor %}
  </ul>
  {% if r.faltantes %}
    <p><strong>Faltan documentos obligatorios:</strong> {{ r.faltantes|join(", ") }}.</p>
  {% endif %}
  {% if r.sin_convertir %}
    <p>No se pudieron abrir (formato no compatible): {{ r.sin_convertir|join(", ") }}.</p>
  {% endif %}
{% endif %}
<p><a href="/descargas">Volver a Documentos</a></p>
"""


@app.route("/descargas/reprocesar/<nombre_interno>", methods=["POST"])
@requiere_login
def reprocesar(nombre_interno):
    resultado, error = None, None
    try:
        resultado = reprocesar_expediente(nombre_interno)
    except ValueError as e:
        error = str(e)
    except Exception as e:
        print(f"[reprocesar] ERROR inesperado con '{nombre_interno}': {e}", file=sys.stderr, flush=True)
        error = f"Ocurrió un error al reprocesar: {e}"
    return render_template_string(
        _envolver_pagina("descargas", "Reprocesar expediente — Validador de Expediente", CONTENIDO_REPROCESO),
        r=resultado, error=error,
    )


def _evento_sse(datos_dict):
    """Da formato a un diccionario como un evento de Server-Sent Events."""
    return "data: " + json.dumps(datos_dict, ensure_ascii=False) + "\n\n"


def _con_latidos(generador, cada=8.0):
    """Corre 'generador' en un hilo y reenvía sus eventos; mientras el hilo
    está ocupado (OCR de un PDF pesado puede tardar bastante sin ceder
    ningún evento) manda un comentario SSE cada 'cada' segundos para que ni
    el celular, ni la red móvil ni el balanceador de Cloud Run den por
    muerta una conexión que no ha movido ni un byte. El navegador ignora
    estas líneas (solo procesa las que empiezan con "data:").

    Si el cliente se desconecta, el hilo sigue hasta terminar (el expediente
    se guarda igual) y limpia su directorio temporal en su propio "finally".
    """
    cola = queue.Queue()
    fin = object()

    def trabajo():
        try:
            for evento in generador:
                cola.put(evento)
        except Exception as e:
            cola.put(_evento_sse({"tipo": "error", "error": str(e)}))
        finally:
            cola.put(fin)

    threading.Thread(target=trabajo, daemon=True).start()
    while True:
        try:
            evento = cola.get(timeout=cada)
        except queue.Empty:
            yield ": latido\n\n"
            continue
        if evento is fin:
            return
        yield evento


def _resumen_de_recepcion(nombre, folio, procesados, categoria_por_ruta, originales_por_ruta=None):
    """Texto de la pantalla final de la carga individual: folio, lista de lo
    que se recibió (y qué no se pudo leer) y qué documentos obligatorios no se
    subieron. El candidato puede tomarle captura, y el equipo de reclutamiento
    puede buscar el folio en Documentos."""
    etiquetas = {campo: etiqueta for campo, etiqueta, _ob in CAMPOS_DOCUMENTOS}
    lineas = [f"Listo: se recibió el expediente de {nombre}.", f"Folio: {folio}"]
    lineas.append("")
    lineas.append(f"Documentos recibidos ({len(procesados)}):")
    originales_por_ruta = originales_por_ruta or {}
    for ruta, fila in procesados[:25]:
        campo = (categoria_por_ruta.get(ruta) or "").lower()
        etiqueta = etiquetas.get(campo, "Otro documento")
        marca = "" if fila.get("legible") else "  (no se pudo leer: vuelve a enviarlo en PDF o con una foto más nítida)"
        # Si era una imagen convertida a PDF, se muestra el nombre que el candidato subió.
        archivo = os.path.basename(originales_por_ruta.get(ruta, ruta))
        lineas.append(f"- {etiqueta}: {archivo}{marca}")
    if len(procesados) > 25:
        lineas.append(f"- ... y {len(procesados) - 25} más")
    recibidos = {(categoria_por_ruta.get(ruta) or "").lower() for ruta, _f in procesados}
    faltan = [etiqueta for campo, etiqueta, obligatorio in CAMPOS_DOCUMENTOS
              if obligatorio and campo not in recibidos]
    if faltan:
        lineas.append("")
        lineas.append("Faltan documentos obligatorios: " + ", ".join(faltan) + ". Envíalos de nuevo con el formulario completo o avisa al equipo de reclutamiento.")
    lineas.append("")
    lineas.append("Toma captura de esta pantalla por si necesitas confirmar tu envío. "
                  "Ya puedes cerrar esta página; el equipo de reclutamiento lo revisará. "
                  "El formulario está listo para el siguiente candidato.")
    return "\n".join(lineas)


def _generar_eventos_validacion(tmp, rutas, candidato, categoria_por_ruta=None, originales_por_ruta=None):
    """Generador que hace todo el trabajo (OCR + Excel) y va cediendo (yield)
    un evento de progreso por cada documento, todo DENTRO de la misma
    petición HTTP de /validar (por eso se manda como Server-Sent Events en
    vez de, por ejemplo, lanzar un hilo aparte y contestar de inmediato):
    tanto Render como Cloud Run le asignan CPU real al contenedor mientras
    haya una petición en curso, pero en Cloud Run en particular el CPU se
    puede congelar en cuanto ya no hay ninguna petición abierta — si el OCR
    seguidor corriera "detrás" en un hilo después de haber contestado ya la
    petición, se podría quedar sin CPU y tardar muchísimo más (o nunca
    terminar) hasta que llegara otra petición.

    A diferencia de antes, al terminar NO se manda el Excel de vuelta al
    navegador: se guarda con guardar_expediente_individual() para que el
    equipo de reclutamiento lo descargue después desde /descargas -este
    formulario es público (sin usuario/contraseña), así que no tiene sentido
    que el candidato se quede con una copia del archivo.

    Al terminar (bien o mal) borra el directorio temporal con los PDFs
    subidos, igual que antes hacía `tempfile.TemporaryDirectory()` — nomás
    que aquí se hace a mano en el "finally" porque ya no se usa ese context
    manager (el directorio tiene que seguir vivo mientras dura el generador).

    'categoria_por_ruta' (opcional) es un dict {ruta: clave_de_CATEGORIAS}
    para forzar la categoría de un documento en vez de dejar que
    ve.procesar_documento la adivine por contenido -así ya sabemos, porque
    el candidato lo subió en el campo "Cuenta bancaria (carátula)", que ESE
    archivo es la cuenta bancaria, aunque el texto que se alcance a leer no
    traiga ninguna de las palabras clave esperadas-. Una ruta que no esté en
    el dict (p.ej. los archivos subidos en "otros") se sigue clasificando
    por contenido, como antes.
    """
    categoria_por_ruta = categoria_por_ruta or {}
    nombre = candidato["nombre"]
    total = len(rutas) + 1  # +1 = paso final de generar el Excel
    hecho = 0
    try:
        print(f"[validar] iniciando expediente de '{nombre}' con {len(rutas)} documento(s)", file=sys.stderr, flush=True)
        yield _evento_sse({"tipo": "progreso", "hecho": hecho, "total": total, "archivo_actual": "Iniciando..."})

        filas = []
        procesados = []  # [(ruta, fila)] de lo que sí se reporta; alimenta el resumen final
        for ruta in rutas:
            t0 = time.time()
            nombre_doc = os.path.basename(ruta)
            yield _evento_sse({"tipo": "progreso", "hecho": hecho, "total": total, "archivo_actual": nombre_doc})
            print(f"[validar]   procesando {nombre_doc} ...", file=sys.stderr, flush=True)
            try:
                fila = ve.procesar_documento(ruta, nombre, categoria_forzada=categoria_por_ruta.get(ruta))
            except Exception as e:
                fila = {
                    "archivo": nombre_doc, "categoria_clave": "ERROR",
                    "categoria": "Error al procesar", "num_paginas": 0, "uso_ocr": False,
                    "legible": False, "texto_muestra": "", "nombre_coincide": None,
                    "detalle": f"Error: {e}",
                }
            print(f"[validar]   listo {nombre_doc} ({time.time() - t0:.1f}s)", file=sys.stderr, flush=True)
            if fila.get("categoria_clave") != ve.ACTA_IGNORADA:  # el acta ya no se pide ni se reporta
                filas.append(fila)
                procesados.append((ruta, fila))
            hecho += 1
            yield _evento_sse({"tipo": "progreso", "hecho": hecho, "total": total, "archivo_actual": nombre_doc})

        yield _evento_sse({"tipo": "progreso", "hecho": hecho, "total": total, "archivo_actual": "Generando Excel..."})

        checklist, extra = ve.construir_reporte(candidato, filas)
        salida = os.path.join(tmp, "expediente.xlsx")
        ve.generar_excel(candidato, filas, checklist, extra, salida)

        # Se guarda el Excel y se COMPRUEBA, volviéndolo a consultar en el
        # almacén, que de verdad quedó (mismo tamaño). Hasta que eso se
        # cumple no se le dice "Listo" al candidato; si falla, se reintenta
        # y, si sigue fallando, se le avisa para que vuelva a enviar.
        tam_excel = os.path.getsize(salida)
        nombre_interno = None
        for intento in range(1, 4):
            candidato_interno = None
            try:
                candidato_interno = guardar_expediente_individual(salida, nombre)
                if verificar_guardado(candidato_interno, tam_excel):
                    nombre_interno = candidato_interno
                    break
                print(f"[validar] AVISO: el expediente de '{nombre}' no se pudo verificar en el almacén "
                      f"(intento {intento}/3)", file=sys.stderr, flush=True)
            except Exception as e:
                print(f"[validar] AVISO: falló el guardado del expediente de '{nombre}' (intento {intento}/3): {e}",
                      file=sys.stderr, flush=True)
            if intento < 3:
                time.sleep(1.5 * intento)
        if not nombre_interno:
            raise RuntimeError(
                "No se pudo guardar tu expediente en el servidor. Inténtalo de nuevo en unos minutos; "
                "si vuelve a pasar, avisa al equipo de reclutamiento.")
        print(f"[validar] expediente de '{nombre}' guardado como '{nombre_interno}' (verificado)", file=sys.stderr, flush=True)

        # Además del Excel, se guarda un ZIP con los documentos originales
        # que subió el candidato (los archivos tal como los subió: si mandó
        # una foto o captura, va la imagen y no el PDF convertido). Los
        # archivos siguen vivos aquí porque el "finally" que los borra corre
        # hasta después de este bloque. Si algo sale mal empaquetándolos NO
        # se interrumpe el flujo -el Excel del expediente, que es lo más
        # importante, ya quedó guardado y verificado-, solo se reporta en el
        # log del servidor.
        originales_por_ruta = originales_por_ruta or {}
        rutas_zip = [originales_por_ruta.get(r, r) for r in rutas]
        zip_guardado = False
        for intento in range(1, 3):
            try:
                nombre_interno_zip = guardar_documentos_originales(rutas_zip, nombre, nombre_interno)
                if verificar_guardado(nombre_interno_zip):
                    zip_guardado = True
                    print(
                        f"[validar] documentos originales de '{nombre}' guardados como '{nombre_interno_zip}' (verificado)",
                        file=sys.stderr, flush=True,
                    )
                    break
                print(f"[validar] AVISO: el ZIP de '{nombre}' no se pudo verificar (intento {intento}/2)",
                      file=sys.stderr, flush=True)
            except Exception as e:
                print(
                    f"[validar] no se pudieron guardar los documentos originales de '{nombre}' (intento {intento}/2): {e}",
                    file=sys.stderr, flush=True,
                )
        if not zip_guardado:
            print(f"[validar] AVISO: el expediente de '{nombre}' quedó SIN ZIP de documentos originales",
                  file=sys.stderr, flush=True)

        folio = folio_de_expediente(nombre_interno)
        hecho = total
        yield _evento_sse({
            "tipo": "listo",
            "hecho": hecho,
            "total": total,
            "folio": folio,
            "mensaje": _resumen_de_recepcion(nombre, folio, procesados, categoria_por_ruta, originales_por_ruta),
        })

        print(f"[validar] expediente de '{nombre}' listo", file=sys.stderr, flush=True)
    except Exception as e:
        # Cualquier error inesperado (no solo los de un documento en
        # particular, que ya se capturan arriba) se reporta al navegador vía
        # el mismo stream en vez de dejar la barra de progreso trabada.
        print(f"[validar] ERROR inesperado con el expediente de '{nombre}': {e}", file=sys.stderr, flush=True)
        yield _evento_sse({"tipo": "error", "error": str(e)})
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


# ---------------------------------------------------------------------------
# Subida por partes (carga individual)
# ---------------------------------------------------------------------------
# Cloud Run limita CADA petición HTTP a 32 MiB. Para que un candidato pueda
# subir más que eso en total, el formulario individual manda cada PDF en su
# propia petición a /subir_parte (que lo deja en un área temporal del mismo
# bucket, bajo "staging/<código>/...", o en disco si no hay bucket) y al final
# /validar recibe solo los datos del formulario y ese código: ahí baja los
# archivos y sigue igual que antes. El bucket se usa (y no el disco) porque
# Cloud Run puede atender cada petición en una instancia distinta.
_TOKEN_SUBIDA_RE = re.compile(r"^[0-9a-f]{32}$")
STAGING_LOCAL_DIR = os.path.join(tempfile.gettempdir(), "validador_staging")
_CAMPOS_VALIDOS_SUBIDA = {c for c, _e, _o in CAMPOS_DOCUMENTOS} | {"otros"}


def _nombre_pdf_seguro(nombre):
    """Solo el nombre del archivo (sin carpetas ni puntos al inicio)."""
    base = os.path.basename((nombre or "").replace("\\", "/")).strip().lstrip(".")
    return base[:150]


def _staging_nombre(campo, orden, nombre):
    return f"{campo}/{int(orden):03d}__{urllib.parse.quote(nombre, safe='')}"


def _staging_guardar(token, campo, orden, nombre, ruta_local):
    clave = _staging_nombre(campo, orden, nombre)
    if GCS_BUCKET_EXPEDIENTES:
        bucket = _cliente_gcs().bucket(GCS_BUCKET_EXPEDIENTES)
        bucket.blob(f"staging/{token}/{clave}").upload_from_filename(ruta_local, content_type="application/pdf")
    else:
        destino = os.path.join(STAGING_LOCAL_DIR, token, clave)
        os.makedirs(os.path.dirname(destino), exist_ok=True)
        shutil.copyfile(ruta_local, destino)


def _staging_bajar_y_borrar(token, dir_destino):
    """Baja a 'dir_destino' todos los archivos de esa subida y los borra del
    área temporal. Regresa [(campo, ruta_local), ...]."""
    partes = []  # (campo, orden, nombre, clave_origen)
    if GCS_BUCKET_EXPEDIENTES:
        bucket = _cliente_gcs().bucket(GCS_BUCKET_EXPEDIENTES)
        prefijo = f"staging/{token}/"
        blobs = list(bucket.list_blobs(prefix=prefijo))
        origenes = [(b, b.name[len(prefijo):]) for b in blobs]
    else:
        base = os.path.join(STAGING_LOCAL_DIR, token)
        origenes = []
        if os.path.isdir(base):
            for campo in sorted(os.listdir(base)):
                for archivo in sorted(os.listdir(os.path.join(base, campo))):
                    origenes.append((os.path.join(base, campo, archivo), f"{campo}/{archivo}"))
    resultado = []
    usados = set()
    for origen, clave in sorted(origenes, key=lambda par: par[1]):
        campo, _, resto = clave.partition("/")
        nombre = urllib.parse.unquote(resto.split("__", 1)[-1]) if "__" in resto else resto
        nombre = _nombre_pdf_seguro(nombre) or "documento.pdf"
        destino = os.path.join(dir_destino, nombre)
        n = 2
        while destino in usados or os.path.exists(destino):
            raiz, ext = os.path.splitext(nombre)
            destino = os.path.join(dir_destino, f"{raiz}_{n}{ext}")
            n += 1
        usados.add(destino)
        if GCS_BUCKET_EXPEDIENTES:
            origen.download_to_filename(destino)
        else:
            shutil.copyfile(origen, destino)
        resultado.append((campo, destino))
    # Ya descargados: se borra el área temporal de esta subida.
    if GCS_BUCKET_EXPEDIENTES:
        for origen, _clave in origenes:
            try:
                origen.delete()
            except Exception:
                pass
    else:
        shutil.rmtree(os.path.join(STAGING_LOCAL_DIR, token), ignore_errors=True)
    return resultado


def _convertir_imagenes_a_pdf(rutas, categoria_por_ruta):
    """Los archivos que no son PDF pero sí imágenes (fotos o capturas de
    pantalla en JPG/PNG...) se convierten a un PDF de una página para que el
    resto del validador (texto, OCR) los pueda leer. Actualiza
    categoria_por_ruta para que el PDF nuevo conserve el campo del formulario
    donde el candidato subió la imagen.

    Regresa (rutas_a_procesar, originales_por_ruta, convertidas, sin_convertir):
    originales_por_ruta mapea cada PDF nuevo a la imagen original, que es la
    que se guarda en el ZIP de documentos originales; sin_convertir son los
    nombres de archivos que no son PDF ni una imagen que se pueda abrir (por
    ejemplo HEIC o un archivo dañado) y se dejan tal cual."""
    nuevas, originales, convertidas, sin_convertir = [], {}, [], []
    for ruta in rutas:
        if ve.es_pdf(ruta):
            nuevas.append(ruta)
            continue
        base = os.path.splitext(ruta)[0]
        destino = base + ".pdf"
        n = 2
        while os.path.exists(destino):
            destino = f"{base}_{n}.pdf"
            n += 1
        if ve.convertir_imagen_a_pdf(ruta, destino):
            nuevas.append(destino)
            originales[destino] = ruta
            if ruta in categoria_por_ruta:
                categoria_por_ruta[destino] = categoria_por_ruta.pop(ruta)
            convertidas.append(os.path.basename(ruta))
        else:
            nuevas.append(ruta)
            sin_convertir.append(os.path.basename(ruta))
    return nuevas, originales, convertidas, sin_convertir


@app.route("/subir_parte", methods=["POST"])
def subir_parte():
    """Recibe UN archivo de la carga individual (ver comentario de arriba)."""
    token = request.form.get("token", "")
    campo = request.form.get("campo", "")
    orden = request.form.get("orden", "0")
    f = request.files.get("archivo")
    if not _TOKEN_SUBIDA_RE.match(token) or campo not in _CAMPOS_VALIDOS_SUBIDA:
        return "Solicitud de subida no válida", 400
    if not (f and f.filename) or not orden.isdigit() or int(orden) > 999:
        return "Solicitud de subida no válida", 400
    nombre = _nombre_pdf_seguro(f.filename)
    if not nombre:
        return "Nombre de archivo no válido", 400
    fd, ruta_tmp = tempfile.mkstemp(prefix="parte_")
    os.close(fd)
    try:
        f.save(ruta_tmp)
        _staging_guardar(token, campo, orden, nombre, ruta_tmp)
    except Exception as e:
        print(f"[subir_parte] ERROR guardando '{nombre}': {e}", file=sys.stderr, flush=True)
        return "No se pudo guardar el archivo en el servidor; inténtalo de nuevo.", 500
    finally:
        if os.path.exists(ruta_tmp):
            os.remove(ruta_tmp)
    print(f"[subir_parte] recibido '{nombre}' ({campo})", file=sys.stderr, flush=True)
    return ("", 204)


@app.route("/error_cliente", methods=["POST"])
def error_cliente():
    """Diagnóstico: el navegador avisa (sendBeacon) cuando falla una subida por
    red, para poder ver en los registros qué dispositivo/navegador y qué error.
    Solo se guarda un texto corto en el registro; no se guarda nada más."""
    texto = request.get_data(as_text=True)[:600].replace("\n", " ")
    print("[cliente] " + texto, file=sys.stderr, flush=True)
    return ("", 204)


@app.route("/validar", methods=["POST"])
def validar():
    nombre = request.form.get("nombre", "").strip()
    rfc = request.form.get("rfc", "").strip()
    curp = request.form.get("curp", "").strip()
    email = request.form.get("email", "").strip()
    nacionalidad = request.form.get("nacionalidad", "").strip()
    estado_civil = request.form.get("estado_civil", "").strip()
    telefono = request.form.get("telefono", "").strip()
    if not nombre:
        return "Falta el nombre del candidato", 400
    if not (email and nacionalidad and estado_civil and telefono):
        return "Faltan datos obligatorios del candidato (E-mail, Nacionalidad, Estado Civil o Teléfono)", 400

    candidato = {
        "nombre": nombre, "rfc": rfc, "curp": curp,
        "email": email, "nacionalidad": nacionalidad,
        "estado_civil": estado_civil, "telefono": telefono,
    }

    # A diferencia de antes, aquí NO se usa `with tempfile.TemporaryDirectory()`
    # porque el directorio tiene que seguir existiendo mientras el generador
    # de eventos (_generar_eventos_validacion) procesa los documentos, y ese
    # generador sigue corriendo después de que esta función ya regresó su
    # Response (Flask lo va consumiendo mientras manda el stream). Se limpia
    # a mano en el "finally" del generador, tanto si todo sale bien como si
    # truena.
    tmp = tempfile.mkdtemp(prefix="expediente_")
    try:
        rutas = []
        # Cada campo del formulario (CAMPOS_DOCUMENTOS) ya nos dice de qué
        # documento se trata -el candidato lo subió específicamente en el
        # campo "Cuenta bancaria (carátula)", "CSF", etc.-, así que se guarda
        # esa categoría por adelantado en vez de dejar que más adelante se
        # adivine solo por el contenido del PDF (ver categoria_por_ruta en
        # _generar_eventos_validacion): si el OCR/texto de ese archivo en
        # particular no trae ninguna de las palabras clave esperadas, antes
        # se quedaba sin clasificar (y sin los datos de esa categoría en el
        # Excel) aunque el candidato lo hubiera subido en el campo correcto.
        # Los archivos de "otros" no tienen un campo/categoría conocida, así
        # que esos sí se siguen clasificando por contenido, como antes.
        categoria_por_ruta = {}
        token_subida = request.form.get("token_subida", "").strip()
        if token_subida:
            # Subida por partes: los archivos ya están en el área temporal.
            if not _TOKEN_SUBIDA_RE.match(token_subida):
                shutil.rmtree(tmp, ignore_errors=True)
                return "Código de subida no válido", 400
            esperados = request.form.get("n_archivos", "")
            partes = _staging_bajar_y_borrar(token_subida, tmp)
            if esperados.isdigit() and len(partes) != int(esperados):
                shutil.rmtree(tmp, ignore_errors=True)
                return (f"Solo llegaron {len(partes)} de {esperados} archivos al servidor. "
                        "No se borró nada: vuelve a intentarlo."), 400
            for campo, ruta in partes:
                rutas.append(ruta)
                if campo != "otros":
                    categoria_por_ruta[ruta] = campo.upper()
        for campo, _etiqueta, _ob in CAMPOS_DOCUMENTOS:
            f = request.files.get(campo)
            if f and f.filename:
                ruta = os.path.join(tmp, f.filename)
                f.save(ruta)
                rutas.append(ruta)
                categoria_por_ruta[ruta] = campo.upper()
        for f in request.files.getlist("otros"):
            if f and f.filename:
                ruta = os.path.join(tmp, f.filename)
                f.save(ruta)
                rutas.append(ruta)

        if not rutas:
            shutil.rmtree(tmp, ignore_errors=True)
            return "No se recibió ningún documento", 400
    except Exception as e:
        shutil.rmtree(tmp, ignore_errors=True)
        return f"Ocurrió un error recibiendo los documentos: {e}", 500

    # Fotos y capturas (JPG/PNG...) -> PDF, para que se puedan leer. Si algo
    # falla aquí no se interrumpe la carga: se sigue con los archivos tal cual.
    originales_por_ruta = {}
    try:
        rutas, originales_por_ruta, convertidas, sin_convertir = _convertir_imagenes_a_pdf(rutas, categoria_por_ruta)
        if convertidas:
            print(f"[validar] '{nombre}': {len(convertidas)} imagen(es) convertida(s) a PDF: {', '.join(convertidas)}",
                  file=sys.stderr, flush=True)
        if sin_convertir:
            print(f"[validar] AVISO '{nombre}': no se pudo convertir (no es PDF ni imagen legible): {', '.join(sin_convertir)}",
                  file=sys.stderr, flush=True)
    except Exception as e:
        print(f"[validar] AVISO '{nombre}': falló la conversión de imágenes a PDF: {e}", file=sys.stderr, flush=True)

    respuesta = Response(
        stream_with_context(_con_latidos(_generar_eventos_validacion(
            tmp, rutas, candidato, categoria_por_ruta, originales_por_ruta))),
        mimetype="text/event-stream",
    )
    # Evita que algún proxy intermedio (nginx, el balanceador de Render/Cloud
    # Run, etc.) guarde el stream en buffer y lo mande todo junto hasta el
    # final -eso volvería inútil la barra de progreso en tiempo real.
    respuesta.headers["Cache-Control"] = "no-cache"
    respuesta.headers["X-Accel-Buffering"] = "no"
    return respuesta


def _generar_eventos_validacion_lote(tmp_raiz, candidatos, reclutador):
    """Generador de eventos SSE para /validar_lote (varios candidatos, un ZIP
    por candidato). 'candidatos' es una lista de dicts:
    {"nombre": str, "ruta_zip": str, "dir_extraccion": str}. 'reclutador' es
    el nombre de quien subió la tanda (campo del formulario de /lote); se
    guarda junto con el Excel consolidado para poder verlo después en
    /descargas.

    Mismo motivo que _generar_eventos_validacion para usar streaming en vez
    de un hilo aparte: Cloud Run solo garantiza CPU mientras la petición HTTP
    esté abierta, y un lote de hasta 10 candidatos puede tardar varios
    minutos.

    Para no acumular en disco los PDFs extraídos de los 10 ZIPs al mismo
    tiempo, se procesa un candidato a la vez y se borra su carpeta de
    extracción antes de pasar al siguiente (no hasta el final del lote).
    """
    total_general = 0
    pdfs_por_candidato = {}
    try:
        # Primera pasada: contar cuántos PDFs trae cada ZIP para poder
        # mostrar un total global correcto desde el primer evento de avance
        # (en vez de ir descubriendo el total sobre la marcha).
        for cand in candidatos:
            try:
                nombres_pdf = ve.listar_pdfs_en_zip(cand["ruta_zip"])
            except Exception as e:
                nombres_pdf = None
                cand["error_zip"] = str(e)
            pdfs_por_candidato[cand["nombre"]] = nombres_pdf
            total_general += len(nombres_pdf) if nombres_pdf else 0
        total_general += len(candidatos)  # +1 paso por candidato: su Excel/consolidado

        hecho_general = 0
        resultados = []
        candidato_total = len(candidatos)

        for idx, cand in enumerate(candidatos, start=1):
            nombre = cand["nombre"]
            nombres_pdf = pdfs_por_candidato.get(nombre)

            if nombres_pdf is None:
                # El ZIP de este candidato venía corrupto o no era un ZIP
                # real: se reporta como error y se sigue con los demás en
                # vez de tronar todo el lote.
                hecho_general += 1
                yield _evento_sse({
                    "tipo": "progreso", "hecho": hecho_general, "total": total_general,
                    "candidato_index": idx, "candidato_total": candidato_total,
                    "candidato_actual": nombre,
                    "archivo_actual": f"Error: el ZIP no se pudo leer ({cand.get('error_zip', 'archivo dañado')})",
                })
                filas_error = [{
                    "archivo": "(ZIP)", "categoria_clave": "ERROR",
                    "categoria": "Error al procesar", "num_paginas": 0, "uso_ocr": False,
                    "legible": False, "texto_muestra": "", "nombre_coincide": None,
                    "detalle": f"No se pudo leer el ZIP: {cand.get('error_zip', 'archivo dañado')}",
                }]
                candidato_dict = {"nombre": nombre, "rfc": "", "curp": ""}
                # Se construye el checklist igual que con un candidato normal
                # (en vez de dejarlo vacío) para que el resumen general marque
                # correctamente a TODOS los documentos obligatorios como
                # faltantes -un checklist vacío se leería como "COMPLETO", que
                # sería incorrecto: en realidad no se pudo revisar nada.
                checklist_error, extra_error = ve.construir_reporte(candidato_dict, filas_error)
                resultados.append({
                    "candidato": candidato_dict,
                    "filas": filas_error,
                    "checklist": checklist_error, "extra": extra_error,
                })
                continue

            print(f"[validar_lote] candidato {idx}/{candidato_total} '{nombre}': {len(nombres_pdf)} documento(s)", file=sys.stderr, flush=True)
            yield _evento_sse({
                "tipo": "progreso", "hecho": hecho_general, "total": total_general,
                "candidato_index": idx, "candidato_total": candidato_total,
                "candidato_actual": nombre, "archivo_actual": "Iniciando...",
            })

            generador = ve.procesar_zip_candidato_progresivo(
                cand["ruta_zip"], nombre, cand["dir_extraccion"], nombres_pdf=nombres_pdf,
            )
            filas = None
            while True:
                try:
                    nombre_archivo = next(generador)
                except StopIteration as parada:
                    filas = parada.value
                    break
                yield _evento_sse({
                    "tipo": "progreso", "hecho": hecho_general, "total": total_general,
                    "candidato_index": idx, "candidato_total": candidato_total,
                    "candidato_actual": nombre, "archivo_actual": nombre_archivo,
                })
                hecho_general += 1
                yield _evento_sse({
                    "tipo": "progreso", "hecho": hecho_general, "total": total_general,
                    "candidato_index": idx, "candidato_total": candidato_total,
                    "candidato_actual": nombre, "archivo_actual": nombre_archivo,
                })

            checklist, extra = ve.construir_reporte({"nombre": nombre, "rfc": "", "curp": ""}, filas or [])
            resultados.append({
                "candidato": {"nombre": nombre, "rfc": "", "curp": ""},
                "filas": filas or [], "checklist": checklist, "extra": extra,
            })

            hecho_general += 1  # paso de "consolidado" de este candidato
            yield _evento_sse({
                "tipo": "progreso", "hecho": hecho_general, "total": total_general,
                "candidato_index": idx, "candidato_total": candidato_total,
                "candidato_actual": nombre, "archivo_actual": "Listo",
            })

            # Se borra la carpeta de extracción de ESTE candidato antes de
            # seguir con el siguiente para no acumular en disco los PDFs
            # extraídos de los 10 ZIPs a la vez.
            shutil.rmtree(cand["dir_extraccion"], ignore_errors=True)

        yield _evento_sse({
            "tipo": "progreso", "hecho": hecho_general, "total": total_general,
            "candidato_total": candidato_total, "archivo_actual": "Generando Excel consolidado...",
        })

        salida = os.path.join(tmp_raiz, "expedientes_lote.xlsx")
        ve.generar_excel_lote(resultados, salida)

        # A partir de este cambio, el Excel consolidado de la carga masiva
        # TAMBIÉN se guarda en el mismo almacenamiento que usa /descargas
        # -catalogado como "Candidatos varios", ya que es un solo archivo con
        # varios candidatos adentro y no tiene sentido listarlo por nombre de
        # candidato-, además de seguir descargándose de inmediato en el
        # navegador como ya hacía. Así el equipo de reclutamiento puede
        # volver a bajarlo después si lo necesita (por ejemplo si alguien
        # perdió la descarga original), igual que los expedientes
        # individuales. Se guarda ANTES de leer los bytes para el navegador
        # porque guardar_expediente_individual() solo necesita la ruta del
        # archivo en disco, no bloquea ni modifica el archivo.
        nombre_interno_lote = guardar_expediente_individual(salida, "Candidatos varios", reclutador=reclutador)
        print(
            f"[validar_lote] expediente consolidado de {len(candidatos)} candidato(s) "
            f"(reclutador: {reclutador}) también guardado en Documentos como '{nombre_interno_lote}'",
            file=sys.stderr, flush=True,
        )

        with open(salida, "rb") as fh:
            data = fh.read()

        nombre_archivo_final = f"expedientes_{len(candidatos)}_candidatos.xlsx"
        yield _evento_sse({
            "tipo": "listo",
            "hecho": total_general,
            "total": total_general,
            "nombre_archivo": nombre_archivo_final,
            "datos_base64": base64.b64encode(data).decode("ascii"),
            "mensaje": (
                f"Listo: se descargó el Excel consolidado de {len(candidatos)} candidato(s) "
                "y también se guardó una copia en Documentos (catalogada como \"Candidatos varios\")."
            ),
        })

        print(f"[validar_lote] lote de {len(candidatos)} candidato(s) listo", file=sys.stderr, flush=True)
    except Exception as e:
        print(f"[validar_lote] ERROR inesperado en el lote: {e}", file=sys.stderr, flush=True)
        yield _evento_sse({"tipo": "error", "error": str(e)})
    finally:
        shutil.rmtree(tmp_raiz, ignore_errors=True)


@app.route("/validar_lote", methods=["POST"])
@requiere_login
def validar_lote():
    reclutador = request.form.get("reclutador", "").strip()
    if not reclutador:
        return "Falta el nombre del reclutador", 400

    tmp_raiz = tempfile.mkdtemp(prefix="lote_")
    try:
        candidatos = []
        for i in range(1, 11):
            nombre = request.form.get(f"nombre_{i}", "").strip()
            archivo = request.files.get(f"zip_{i}")
            tiene_archivo = bool(archivo and archivo.filename)

            if not nombre and not tiene_archivo:
                continue  # fila vacía: se ignora sin quejarse

            if not nombre or not tiene_archivo:
                shutil.rmtree(tmp_raiz, ignore_errors=True)
                return (
                    f"La fila {i} está incompleta: hace falta "
                    + ("el nombre del candidato" if not nombre else "el archivo ZIP")
                    + ". Llena ambos campos de esa fila o déjala vacía por completo.",
                    400,
                )

            dir_candidato = os.path.join(tmp_raiz, f"candidato_{i}")
            os.makedirs(dir_candidato, exist_ok=True)
            ruta_zip = os.path.join(dir_candidato, "expediente.zip")
            archivo.save(ruta_zip)
            dir_extraccion = os.path.join(dir_candidato, "extraidos")
            os.makedirs(dir_extraccion, exist_ok=True)
            candidatos.append({"nombre": nombre, "ruta_zip": ruta_zip, "dir_extraccion": dir_extraccion})

        if not candidatos:
            shutil.rmtree(tmp_raiz, ignore_errors=True)
            return "No se recibió ningún candidato (nombre + ZIP)", 400

        if len(candidatos) > 10:
            shutil.rmtree(tmp_raiz, ignore_errors=True)
            return "Solo se permiten hasta 10 candidatos por tanda", 400
    except Exception as e:
        shutil.rmtree(tmp_raiz, ignore_errors=True)
        return f"Ocurrió un error recibiendo los archivos: {e}", 500

    respuesta = Response(
        stream_with_context(_con_latidos(_generar_eventos_validacion_lote(tmp_raiz, candidatos, reclutador))),
        mimetype="text/event-stream",
    )
    respuesta.headers["Cache-Control"] = "no-cache"
    respuesta.headers["X-Accel-Buffering"] = "no"
    return respuesta


if __name__ == "__main__":
    # En Render (y la mayoría de hostings) el puerto real llega en la
    # variable de entorno PORT; localmente usamos 5000 por default.
    puerto = int(os.environ.get("PORT", 5000))
    debug_local = os.environ.get("FLASK_DEBUG", "0") == "1"
    app.run(debug=debug_local, host="0.0.0.0", port=puerto)
