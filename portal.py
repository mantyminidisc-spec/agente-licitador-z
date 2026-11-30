# -*- coding: utf-8 -*-
"""
===============================================================================
LICITAIA · PORTAL DE ENTREGABLES (v2)
===============================================================================
Sirve una página privada por proyecto, con enlace con token, descarga en ZIP y
SUBIDA de anexos (para los documentos que el portal oficial no permite bajar:
EETT, BAE, formularios) + botón para regenerar la auditoría con ellos.

Rutas
    GET  /salud                       estado del servicio (JSON)
    GET  /p/<token>                   página del proyecto
    GET  /p/<token>/zip               descarga todo el paquete
    GET  /p/<token>/f/<archivo>       descarga un archivo
    GET  /p/<token>/a/<adjunto>       descarga un adjunto original
    POST /p/<token>/subir             sube anexos (multipart)
    POST /p/<token>/reprocesar        relanza el agente con los anexos subidos

Variables de entorno
    LICITAIA_DATA_DIR   carpeta de datos (por defecto /data)
    PORTAL_SECRETO      secreto para firmar los tokens
    PORTAL_PUERTO       puerto de escucha (por defecto 8090)
    PORTAL_URL_BASE     URL pública, ej. https://licitaia.duckdns.org
===============================================================================
"""
import hashlib
import hmac
import json
import os
import re
import shutil
import subprocess
import sys
import time
import zipfile

try:
    import portal_ui
except Exception:
    portal_ui = None
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from urllib.parse import quote, unquote

RAIZ = os.getenv("LICITAIA_DATA_DIR") or os.getcwd()
ENTREGABLES = os.path.join(RAIZ, "Entregables_Drive_GoviLicit")
SECRETO = os.getenv("PORTAL_SECRETO", "cambia-este-secreto-licitaia").encode("utf-8")
PUERTO = int(os.getenv("PORTAL_PUERTO", "8090"))
URL_BASE = os.getenv("PORTAL_URL_BASE", "").rstrip("/")
MAX_ZIP = 80 * 1024 * 1024
MAX_SUBIDA = 60 * 1024 * 1024
BLOQUEO = os.path.join(RAIZ, "portal_reproceso.lock")
RUTA_LOGO = os.path.join(RAIZ, "logo.png")
PLAN_COMERCIAL = (os.getenv("PLAN_COMERCIAL") or "PRO").strip().upper()

_cache = {"t": 0.0, "proyectos": {}}

# Qué documentos conviene subir para una auditoría técnica completa.
# Cada institución entrega las bases con nombres distintos, así que se aceptan
# muchas variantes (TR, TDR, anexos técnicos, especificaciones, etc.).
CHECKLIST = [
    ("Bases administrativas (BAE / BAG / DAE)",
     ("bae", "bag", "bases", "administrativ", "dae")),
    ("Especificaciones o bases técnicas (EETT / TR / TDR)",
     ("eett", "tecnica", "técnica", "tecnicos", "técnicos", "especificacion",
      "especificación", "termino", "término", "tr_", "tdr", "referencia")),
    ("Formularios, anexos y económicos",
     ("formato", "anexo", "declaracion", "declaración", "carta", "economico", "económico")),
]


# ---------------------------------------------------------------------------
# Utilidades
# ---------------------------------------------------------------------------
def _version_agente():
    """Lee la versión del agente desde el archivo del contenedor."""
    import re as _re
    for ruta in ("/app/agente_licitador_z.py",
                 os.path.join(os.path.dirname(os.path.abspath(__file__)), "agente_licitador_z.py")):
        try:
            with open(ruta, encoding="utf-8") as f:
                for linea in f:
                    if linea.startswith("VERSION_LICITAIA"):
                        return linea.split("=")[-1].strip().strip('\"').strip(chr(39))
        except Exception:
            continue
    return "desconocida"


def _estado_escaneo():
    """Si el agente automático está prendido o apagado (ESCANEO_ACTIVO)."""
    valor = (os.getenv("ESCANEO_ACTIVO", "1") or "").strip().lower()
    apagado = valor in ("0", "no", "false", "off", "nunca", "desactivado")
    return "desactivado" if apagado else "activo"


def _token(codigo):
    firma = hmac.new(SECRETO, str(codigo).encode("utf-8"), hashlib.sha256).hexdigest()
    return firma[:20]


def _formato_clp(valor):
    try:
        return "$" + f"{int(valor):,}".replace(",", ".")
    except Exception:
        return "$0"


def _proyectos(recargar=False):
    ahora = datetime.now().timestamp()
    if not recargar and (ahora - _cache["t"]) < 20 and _cache["proyectos"]:
        return _cache["proyectos"]
    encontrados = {}
    for raiz, _, archivos in os.walk(ENTREGABLES):
        if "manifest.json" not in archivos:
            continue
        ruta = os.path.join(raiz, "manifest.json")
        try:
            with open(ruta, "r", encoding="utf-8") as f:
                datos = json.load(f)
        except Exception:
            continue
        codigo = str(datos.get("codigo") or os.path.basename(raiz))
        datos["_carpeta"] = raiz
        datos["_codigo"] = codigo
        encontrados[_token(codigo)] = datos
    _cache["t"] = ahora
    _cache["proyectos"] = encontrados
    return encontrados


def _leer_manifest(carpeta):
    try:
        with open(os.path.join(carpeta, "manifest.json"), encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def _guardar_manifest(carpeta, datos):
    try:
        with open(os.path.join(carpeta, "manifest.json"), "w", encoding="utf-8") as f:
            json.dump(datos, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def _archivos(carpeta):
    salida = []
    es_emprende = PLAN_COMERCIAL in ("EMPRE", "EMPRENDE", "BASICO")
    for nombre in sorted(os.listdir(carpeta)):
        ruta = os.path.join(carpeta, nombre)
        if not os.path.isfile(ruta) or nombre == "manifest.json":
            continue
        # el plan Emprende no incluye informe financiero ni planilla
        if es_emprende:
            nombre_upper = nombre.upper()
            if nombre_upper.startswith("DOC3") or nombre_upper.startswith("PLANILLA"):
                continue
        if nombre.startswith("."):
            continue
        if nombre.lower().endswith((".json", ".log", ".tmp", ".lock", ".html", ".eml")):
            continue
        if "CORREO_PENDIENTE" in nombre.upper():
            continue
        if nombre.upper().startswith("PLANILLA_SIMULADA"):
            continue
        salida.append({"nombre": nombre, "bytes": os.path.getsize(ruta)})
    return salida


def _adjuntos(carpeta):
    salida = []
    ruta_adj = os.path.join(carpeta, "adjuntos")
    if not os.path.isdir(ruta_adj):
        return salida
    for raiz, _, archivos in os.walk(ruta_adj):
        for nombre in sorted(archivos):
            if nombre.startswith("."):
                continue
            # Archivos internos del agente: no son adjuntos del portal
            if nombre.upper().startswith(("FICHA_TEXTO_", "CORREO_PENDIENTE", "MANIFEST")):
                continue
            ruta = os.path.join(raiz, nombre)
            relativo = os.path.relpath(ruta, ruta_adj).replace("\\", "/")
            salida.append({"nombre": relativo, "bytes": os.path.getsize(ruta)})
    return salida


def _zip_proyecto(carpeta):
    buffer = BytesIO()
    total = 0
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        for raiz, _, archivos in os.walk(carpeta):
            for nombre in sorted(archivos):
                if nombre.startswith("."):
                    continue
                ruta = os.path.join(raiz, nombre)
                total += os.path.getsize(ruta)
                if total > MAX_ZIP:
                    break
                zf.write(ruta, os.path.relpath(ruta, carpeta))
    return buffer.getvalue()


def _leer_multipart(cuerpo, tipo_contenido):
    """Parser multipart mínimo (sin dependencias)."""
    m = re.search(r"boundary=([^;]+)", tipo_contenido or "")
    if not m:
        return []
    limite = m.group(1).strip().strip('"').encode()
    archivos = []
    for parte in cuerpo.split(b"--" + limite):
        if b"filename=" not in parte:
            continue
        cabecera, _, datos = parte.partition(b"\r\n\r\n")
        mf = re.search(rb'filename="([^"]*)"', cabecera)
        if not mf:
            continue
        nombre = os.path.basename(mf.group(1).decode("utf-8", "ignore"))
        datos = datos.rstrip(b"\r\n")
        if datos[-2:] == b"--":
            datos = datos[:-2].rstrip(b"\r\n")
        if nombre and datos:
            archivos.append((nombre, datos))
    return archivos


def _agente_python():
    for ruta in ("/app/agente_licitador_z.py",
                 os.path.join(os.path.dirname(os.path.abspath(__file__)), "agente_licitador_z.py")):
        if os.path.isfile(ruta):
            return ruta
    return ""


def _lanzar_reproceso(codigo):
    """Lanza el agente en segundo plano. Devuelve (ok, mensaje)."""
    if os.path.exists(BLOQUEO):
        try:
            with open(BLOQUEO, encoding="utf-8") as f:
                pid = int((f.read() or "0").strip())
            os.kill(pid, 0)
            return False, "Ya hay un procesamiento en curso."
        except Exception:
            pass
    script = _agente_python()
    if not script:
        return False, "No se encontró el agente en el contenedor."
    registro = os.path.join(RAIZ, f"reproceso_{codigo}.log")
    try:
        with open(registro, "ab") as salida:
            proceso = subprocess.Popen(
                [sys.executable, script, "--reprocesar", codigo],
                cwd=os.path.dirname(script), stdout=salida, stderr=subprocess.STDOUT,
            )
        with open(BLOQUEO, "w", encoding="utf-8") as f:
            f.write(str(proceso.pid))
        return True, f"Reproceso iniciado (PID {proceso.pid}). Revisa el registro {registro}"
    except Exception as e:
        return False, f"No se pudo iniciar: {e}"


# ---------------------------------------------------------------------------
# HTML
# ---------------------------------------------------------------------------
PLANTILLA = """<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="robots" content="noindex, nofollow">
<title>{codigo} · LICITAIA</title>
<style>
 :root {{ --azul:#1f2a44; --gris:#6b7280; --linea:#e5e7eb; --fondo:#f7f8fa; }}
 * {{ box-sizing:border-box; }}
 body {{ margin:0; font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Arial,sans-serif;
        color:#111827; background:var(--fondo); }}
 header {{ background:var(--azul); color:#fff; padding:22px 24px; }}
 header .marca {{ font-size:13px; letter-spacing:.14em; opacity:.75; text-transform:uppercase; }}
 header h1 {{ margin:8px 0 4px; font-size:22px; font-weight:600; line-height:1.25; }}
 header .meta {{ font-size:13px; opacity:.8; }}
 main {{ max-width:880px; margin:0 auto; padding:24px; }}
 .tarjeta {{ background:#fff; border:1px solid var(--linea); border-radius:10px; padding:20px; margin-bottom:16px; }}
 .kpis {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(150px,1fr)); gap:12px; margin-bottom:16px; }}
 .kpi {{ background:#fff; border:1px solid var(--linea); border-radius:10px; padding:14px 16px; }}
 .kpi .et {{ font-size:10px; letter-spacing:.1em; text-transform:uppercase; color:var(--gris); }}
 .kpi .va {{ font-size:19px; font-weight:600; color:var(--azul); margin-top:4px; }}
 .kpi .no {{ font-size:11px; color:var(--gris); }}
 h2 {{ font-size:12px; letter-spacing:.1em; text-transform:uppercase; color:var(--azul);
      border-bottom:1px solid var(--azul); padding-bottom:6px; margin:0 0 12px; }}
 table {{ width:100%; border-collapse:collapse; font-size:13px; }}
 td {{ padding:7px 4px; border-bottom:1px solid var(--linea); }}
 td.n {{ text-align:right; color:var(--gris); white-space:nowrap; }}
 a.boton, button.boton {{ display:inline-block; background:var(--azul); color:#fff; text-decoration:none;
           padding:12px 20px; border-radius:8px; font-weight:600; font-size:14px; border:none; cursor:pointer; }}
 a.boton:hover, button.boton:hover {{ opacity:.9; }}
 a.link {{ color:#1d4ed8; text-decoration:none; font-size:13px; }}
 footer {{ text-align:center; color:var(--gris); font-size:11px; padding:24px; }}
 .aviso {{ background:#fff7ed; border:1px solid #fed7aa; color:#9a3412; font-size:12px;
          padding:10px 12px; border-radius:8px; }}
 .ok {{ background:#f0fdf4; border:1px solid #bbf7d0; color:#166534; font-size:12px;
       padding:10px 12px; border-radius:8px; margin-bottom:12px; }}
 .falta {{ background:#fffbeb; border:1px solid #fde68a; color:#92400e; font-size:12px;
          padding:10px 12px; border-radius:8px; margin-bottom:12px; }}
 .lista-check {{ list-style:none; padding:0; margin:0 0 14px; font-size:13px; }}
 .lista-check li {{ padding:5px 0; }}
 .si {{ color:#166534; font-weight:600; }}
 .no {{ color:#b45309; font-weight:600; }}
 input[type=file] {{ font-size:13px; margin:8px 0 12px; width:100%; }}
 .ayuda {{ font-size:12px; color:var(--gris); }}
</style>
</head>
<body>
<header>
  <div class="marca">LICITAIA · entregables</div>
  <h1>{nombre}</h1>
  <div class="meta">{organismo} · Proceso {codigo} · {tipo}</div>
</header>
<main>
  {aviso}
  <div class="kpis">
    <div class="kpi"><div class="et">Presupuesto</div><div class="va">{presupuesto}</div><div class="no">IVA incluido</div></div>
    <div class="kpi"><div class="et">Oferta recomendada</div><div class="va">{oferta}</div><div class="no">con IVA</div></div>
    <div class="kpi"><div class="et">Cierre</div><div class="va" style="font-size:15px">{cierre}</div><div class="no">plazo fatal</div></div>
  </div>

  {boton_portal}

  {bloque_logo}

  <div class="tarjeta">
    <h2>Documentos del proyecto</h2>
    <table>
      {filas}
    </table>
    <p style="margin:18px 0 0"><a class="boton" href="/p/{token}/zip">Descargar todo (ZIP)</a></p>
  </div>

  {bloque_adjuntos}

  {bloque_anexos}

  <div class="tarjeta">
    <h2>Cómo se usa</h2>
    <p style="font-size:13px; line-height:1.6; margin:0">
      Descarga el ZIP y revisa el <b>DOC 2</b> (cotización). El <b>DOC 1</b> es tu
      auditoría interna y el <b>Excel</b> el respaldo financiero. Si quieres otro
      precio, pídelo por WhatsApp y se regeneran los documentos.
    </p>
  </div>

  <div class="aviso">
    Enlace privado. No lo compartas: da acceso a la información comercial de este proyecto.
  </div>
</main>
<footer>Generado por LICITAIA · documento válido como respaldo de postulación</footer>

<div id="listo" style="display:none;position:fixed;left:50%;top:18px;transform:translateX(-50%);
     background:#0f766e;color:#fff;padding:14px 22px;border-radius:12px;font-weight:600;
     box-shadow:0 10px 30px rgba(0,0,0,.25);z-index:99;text-align:center">
  ✅ Análisis actualizado. Recargando…
</div>
<script>
(function () {{
  var inicial = "{marca_inicial}";
  var objetivo = "/p/{token}/estado";
  var mostrado = false;
  setInterval(function () {{
    if (mostrado) return;
    fetch(objetivo, {{ cache: "no-store" }})
      .then(function (r) {{ return r.json(); }})
      .then(function (d) {{
        if (String(d.doc1) !== inicial && d.doc1) {{
          mostrado = true;
          document.getElementById("listo").style.display = "block";
          setTimeout(function () {{ location.href = "/p/{token}"; }}, 1800);
        }}
      }})
      .catch(function () {{}});
  }}, 12000);
}})();
</script>
</body>
</html>
"""


def _estado_analisis(carpeta):
    """Para que la página avise sola cuando el análisis quedó actualizado."""
    doc1 = 0
    generado = ""
    try:
        for nombre in os.listdir(carpeta):
            if nombre.upper().startswith("DOC1_") and nombre.upper().endswith(".DOCX"):
                doc1 = int(os.path.getmtime(os.path.join(carpeta, nombre)))
    except Exception:
        doc1 = 0
    try:
        with open(os.path.join(carpeta, "manifest.json"), encoding="utf-8") as f:
            generado = str((json.load(f) or {}).get("generado") or "")
    except Exception:
        generado = ""
    return {"doc1": doc1, "generado": generado}


def _ruta_cotizacion(carpeta):
    return os.path.join(carpeta, "cotizacion_editada.json")


def _leer_cotizacion(carpeta):
    try:
        with open(_ruta_cotizacion(carpeta), encoding="utf-8") as f:
            return json.load(f) or {}
    except Exception:
        return {}


def _guardar_cotizacion(carpeta, datos):
    ruta = _ruta_cotizacion(carpeta)
    with open(ruta, "w", encoding="utf-8") as f:
        json.dump(datos, f, ensure_ascii=False, indent=2)
    return ruta


def _solo_digitos(texto, defecto=0):
    """Convierte '5.200.000', '5,200,000' o '$5.200.000' en 5200000."""
    try:
        limpio = "".join(c for c in str(texto) if c.isdigit())
        return int(limpio) if limpio else int(defecto)
    except Exception:
        return int(defecto)


def _iva_fraccion(valor, defecto=0.19):
    """Acepta 19, 0.19 o "19%" y devuelve la fracción."""
    try:
        numero = float(str(valor).replace("%", "").replace(",", ".").strip())
    except Exception:
        return defecto
    if numero > 1:
        numero = numero / 100.0
    return numero if 0 < numero < 1 else defecto


def _costo_del_desglose(cot):
    """Costo interno del desglose; si está vacío, el que quedó guardado."""
    desglose = (_solo_digitos(cot.get("horas") or 0) * _solo_digitos(cot.get("valor_hora") or 0)
                + _solo_digitos(cot.get("cloud") or 0)
                + _solo_digitos(cot.get("gestion") or 0))
    return desglose if desglose > 0 else _solo_digitos(cot.get("costo") or 0)


def _acomodar_pcts(p1, p2, p3):
    """Deja los tres escenarios ordenados y separados, dentro de 50%-99%."""
    p1, p2, p3 = float(p1), float(p2), float(p3)
    p2 = min(0.99, max(0.50, p2))
    p3 = min(0.99, max(p3, p2 + 0.01))
    if p3 <= p2:
        p2 = max(0.50, p3 - 0.01)
    p1 = max(0.50, min(p1, p2 - 0.01))
    if p1 >= p2:
        p1 = max(0.50, p2 - 0.01)
    if p1 >= p2:
        p2 = min(0.99, p1 + 0.01)
    if p3 <= p2:
        p3 = min(0.99, p2 + 0.01)
    if not (p1 < p2 < p3):
        p1, p2, p3 = 0.78, 0.80, 0.85
    return round(p1, 4), round(p2, 4), round(p3, 4)


def _estado_economico(proyecto):
    """Verdad única de los montos del proyecto.

    La usan la planilla, la cotización, el KPI, el historial y el Word que se
    descarga, para que no puedan mostrar cifras distintas.

    Regla: si el cliente escribió un monto, ese monto manda y los porcentajes
    se acomodan a él; si eligió un escenario (competitivo / conservador), manda
    el escenario.
    """
    carpeta = proyecto.get("_carpeta") or ""
    cot = _leer_cotizacion(carpeta)
    presupuesto = _solo_digitos(cot.get("presupuesto")
                                or proyecto.get("presupuesto_clp") or 0)
    iva = _iva_fraccion(cot.get("iva"))
    costo = _costo_del_desglose(cot)
    estudio = _pcts_del_estudio(carpeta)

    base = 0.80
    referencia = _solo_digitos(cot.get("monto") or proyecto.get("oferta_bruta_clp") or 0)
    if presupuesto and referencia:
        base = min(0.99, max(0.50, referencia / float(presupuesto)))

    p1 = _pct_seguro(cot.get("pct1"), estudio.get("pct1", max(0.50, base - 0.02)))
    p2 = _pct_seguro(cot.get("pct2"), estudio.get("pct2", base))
    p3 = _pct_seguro(cot.get("pct3"), estudio.get("pct3", min(0.99, base + 0.05)))
    if not _pcts_coherentes(p1, p2, p3):
        p1, p2, p3 = _acomodar_pcts(p1, p2, p3)

    elegido = str(cot.get("escenario_cotizacion") or "recomendado").lower()
    if elegido not in ("competitivo", "recomendado", "conservador", "mi_precio"):
        elegido = "recomendado"

    monto_guardado = _solo_digitos(cot.get("monto")
                                   or proyecto.get("oferta_bruta_clp") or 0)
    # Un monto sobre el presupuesto oficial no se puede ofertar: no se aplica.
    tope_excedido = bool(presupuesto and monto_guardado > presupuesto)
    ajustado = False
    if (elegido in ("recomendado", "mi_precio") and presupuesto > 0
            and 0 < monto_guardado <= presupuesto):
        bruto_actual = int(round(presupuesto * p2))
        if abs(monto_guardado - bruto_actual) > 500:
            # el monto escrito a mano manda: los porcentajes se acomodan a él
            p1, p2, p3 = _acomodar_pcts(p1, monto_guardado / float(presupuesto), p3)
            ajustado = True

    if portal_ui is not None:
        filas = portal_ui.calcular_escenarios(
            presupuesto, iva, costo,
            [(u"Competitivo", p1), (u"Recomendado", p2), (u"Conservador", p3)])
    else:
        filas = []
        for nombre_esc, pct in ((u"Competitivo", p1), (u"Recomendado", p2),
                                (u"Conservador", p3)):
            bruto = int(round(presupuesto * pct)) if presupuesto else 0
            neto = int(round(bruto / (1 + iva))) if (1 + iva) else 0
            ganancia = neto - costo
            filas.append({"escenario": nombre_esc, "pct": pct, "bruto": bruto, "neto": neto,
                          "iva": bruto - neto, "costo": costo, "ganancia": ganancia,
                          "margen": (ganancia / neto * 100) if neto else 0,
                          "roi": (ganancia / costo * 100) if costo else 0})

    indice = {"competitivo": 0, "recomendado": 1, "conservador": 2}.get(elegido, 1)
    if elegido in ("recomendado", "mi_precio"):
        if tope_excedido:
            monto = filas[indice]["bruto"] if filas else 0
        elif presupuesto and ajustado:
            monto = int(round(presupuesto * p2))
        else:
            monto = monto_guardado
        if not monto and filas:
            monto = filas[indice]["bruto"]
    else:
        monto = filas[indice]["bruto"] if filas else monto_guardado

    if not monto:
        monto = _recomendado_del_estudio(carpeta) or (
            int(round(presupuesto * base)) if presupuesto else 0)
    neto = int(round(monto / (1 + iva))) if monto else 0
    return {
        "presupuesto": presupuesto,
        "iva": iva,
        "costo": costo,
        "pct1": p1,
        "pct2": p2,
        "pct3": p3,
        "filas": filas,
        "elegido": elegido,
        "monto": int(monto),
        "monto_pedido": int(monto_guardado),
        "tope_excedido": tope_excedido,
        "neto": neto,
        "iva_clp": int(monto) - neto,
        "ajustado": ajustado,
    }


def _monto_recomendado(proyecto):
    """Monto con IVA que el cliente eligió para la cotización."""
    try:
        return int(_estado_economico(proyecto)["monto"])
    except Exception:
        return int(proyecto.get("oferta_bruta_clp") or 0)


def _sellar_doc2(carpeta, proyecto=None):
    """Reescribe el Word de la cotización con los montos que están guardados.

    Se llama al guardar la planilla o la cotización, y antes de descargar el
    archivo. Si la plantilla no está disponible, el portal sigue funcionando:
    solo se omite la regeneración.
    """
    try:
        import cotizacion_docx
    except Exception as error:
        print(f"   [PORTAL] sin plantilla DOC2 ({error}): no se regenera el Word")
        return ""
    try:
        estado = _estado_economico(proyecto or {"_carpeta": carpeta})
        ruta = cotizacion_docx.generar_desde_carpeta(
            carpeta, monto=estado["monto"], neto=estado["neto"],
            iva=estado["iva"], presupuesto=estado["presupuesto"])
        if ruta:
            print(f"   [PORTAL] DOC2 regenerado: {os.path.basename(ruta)} "
                  f"por ${estado['monto']:,} CLP".replace(",", "."))
        return ruta
    except Exception as error:
        print(f"   [PORTAL] no se pudo regenerar el DOC2: {error}")
        return ""


def _doc2_actualizado(carpeta):
    """True si el Word de la cotización es más nuevo que los datos guardados."""
    try:
        doc2 = [n for n in os.listdir(carpeta)
                if n.upper().startswith("DOC2") and n.lower().endswith(".docx")]
    except Exception:
        return True
    if not doc2:
        return True
    try:
        marca = 0
        for nombre in ("cotizacion_editada.json", "datos_informe.json"):
            ruta = os.path.join(carpeta, nombre)
            if os.path.isfile(ruta):
                marca = max(marca, os.path.getmtime(ruta))
        if marca:
            for nombre in doc2:
                if os.path.getmtime(os.path.join(carpeta, nombre)) < marca - 1:
                    return False
    except Exception:
        return True
    return True


def _sensibilidad(presupuesto, iva, costo, desde=0.70, hasta=0.99, paso=0.02,
                  pct_competencia=0.85, peso_precio=0.40):
    """Tabla de sensibilidad igual a la del Excel: puntaje y probabilidad por precio."""
    import math
    filas = []
    desde = max(0.50, float(desde or 0.70))
    hasta = min(0.99, max(desde + 0.02, float(hasta or 0.99)))
    pct = desde
    while pct <= hasta + 0.0001:
        bruto = int(round(presupuesto * pct))
        neto = int(round(bruto / (1 + iva))) if (1 + iva) else 0
        ganancia = neto - costo
        margen = (ganancia / neto * 100) if neto else 0
        if pct <= 0:
            pct = 0.01
        puntaje = (peso_precio * 100) * min(1.0, pct_competencia / pct) + (1 - peso_precio) * 100
        x = (pct_competencia - pct) / 0.035
        try:
            prob = 1.0 / (1.0 + math.exp(-x))
        except Exception:
            prob = 0.0
        filas.append({"pct": pct, "bruto": bruto, "neto": neto, "ganancia": ganancia,
                      "margen": margen, "puntaje": puntaje, "prob": prob * 100})
        pct = round(pct + paso, 4)
    return filas


def _pcts_coherentes(p1, p2, p3):
    """Los tres escenarios deben ir en orden ascendente y dentro de rango razonable."""
    try:
        valores = [float(p1), float(p2), float(p3)]
    except Exception:
        return False
    if not all(0.50 <= v <= 0.99 for v in valores):
        return False
    if not (valores[0] < valores[1] < valores[2]):
        return False
    if (valores[2] - valores[0]) < 0.02:
        return False
    return True


def _pct_seguro(valor, defecto):
    """Devuelve una fracción válida; si el dato guardado es basura, usa el valor del documento."""
    try:
        v = float(valor)
    except Exception:
        return round(float(defecto), 4)
    if v > 1.5:
        v = v / 100.0
    if v > 1.0 or v < 0.40:
        return round(float(defecto), 4)
    return round(v, 4)


def _pcts_del_estudio(carpeta):
    """Lee los porcentajes de tope del estudio financiero del agente."""
    try:
        datos = _leer_datos_informe(carpeta)
        estudio = (datos.get("informes") or {}).get("estudio_financiero_escenarios") or {}
    except Exception:
        return {}
    claves = ["escenario_1_competitivo_agresivo",
              "escenario_2_equilibrado_recomendado",
              "escenario_3_premium_alta_gama"]
    salida = {}
    for pos, clave in enumerate(claves, 1):
        bloque = estudio.get(clave)
        if not isinstance(bloque, dict):
            continue
        try:
            pct = float(bloque.get("porcentaje_tope") or 0)
        except Exception:
            continue
        if pct > 1.5:
            pct = pct / 100.0
        if 0.50 <= pct <= 1.0:
            salida["pct%d" % pos] = round(pct, 4)
            total = bloque.get("total_bruto_clp")
            if total:
                salida["bruto%d" % pos] = _solo_digitos(total)
    return salida


def _recomendado_del_estudio(carpeta):
    """Monto bruto del escenario recomendado según el estudio del agente."""
    try:
        datos = _leer_datos_informe(carpeta)
        estudio = (datos.get("informes") or {}).get("estudio_financiero_escenarios") or {}
        bloque = estudio.get("escenario_2_equilibrado_recomendado") or {}
        monto = _solo_digitos(bloque.get("total_bruto_clp") or 0)
        return monto
    except Exception:
        return 0


def _valores_planilla(proyecto):
    """Datos de entrada de la planilla: ficha + lo que el cliente ya editó.

    Los porcentajes y el monto salen del motor único, así la planilla muestra
    exactamente lo mismo que la cotización y que el Word descargado.
    """
    cot = _leer_cotizacion(proyecto["_carpeta"])
    estado = _estado_economico(proyecto)
    horas = _solo_digitos(cot.get("horas") or 0)
    valor_hora = _solo_digitos(cot.get("valor_hora") or 0)
    cloud = _solo_digitos(cot.get("cloud") or 0)
    gestion = _solo_digitos(cot.get("gestion") or 0)
    try:
        margen_obj = float(cot.get("margen_objetivo") or 0.35)
    except Exception:
        margen_obj = 0.35
    if margen_obj > 1:
        margen_obj = margen_obj / 100.0
    if not (0 < margen_obj < 1):
        margen_obj = 0.35
    return {
        "presupuesto": estado["presupuesto"],
        "iva": estado["iva"],
        "costo": estado["costo"],
        "horas": horas,
        "valor_hora": valor_hora,
        "cloud": cloud,
        "gestion": gestion,
        "neto": _solo_digitos(cot.get("neto") or 0),
        "margen_objetivo": margen_obj,
        "pct1": estado["pct1"],
        "pct2": estado["pct2"],
        "pct3": estado["pct3"],
        "escenario_cotizacion": estado["elegido"],
    }


def _valores_simulador(proyecto):
    cot = _leer_cotizacion(proyecto["_carpeta"])
    presupuesto = int(proyecto.get("presupuesto_clp") or 0)
    oferta = int(cot.get("monto") or proyecto.get("oferta_bruta_clp") or 0)
    costo = int(cot.get("costo") or (oferta * 0.42) or 0)
    base = (oferta / presupuesto) if presupuesto else 0.80
    return {
        "presupuesto": presupuesto,
        "iva": 0.19,
        "costo": costo,
        "pct1": round(max(0.70, base - 0.02), 2),
        "pct2": round(base, 2),
        "pct3": round(min(0.99, base + 0.05), 2),
    }


RUTA_BANCO_JSON = os.path.join(RAIZ, "datos_bancarios.json")
CARPETA_BANCO = os.path.join(RAIZ, "banco")


def _leer_banco():
    try:
        with open(RUTA_BANCO_JSON, encoding="utf-8") as f:
            return json.load(f) or {}
    except Exception:
        return {}


def _guardar_banco(datos):
    try:
        os.makedirs(os.path.dirname(RUTA_BANCO_JSON), exist_ok=True)
        with open(RUTA_BANCO_JSON, "w", encoding="utf-8") as f:
            json.dump(datos, f, ensure_ascii=False, indent=2)
        return True
    except Exception as e:
        print(f"   [PORTAL] no se pudo guardar datos bancarios: {e}")
        return False


def _ruta_certificado():
    for extension in (".pdf", ".png", ".jpg", ".jpeg"):
        ruta = os.path.join(CARPETA_BANCO, "certificado" + extension)
        if os.path.isfile(ruta):
            return ruta
    return ""


def _pdf_simple(lineas, destino):
    """Escribe un PDF de una página sin dependencias externas."""
    def _esc_pdf(texto):
        return (texto.replace("\\", r"\\").replace("(", r"\(").replace(")", r"\)")
                .encode("latin-1", "replace").decode("latin-1"))
    contenido = ["BT", "/F1 11 Tf", "60 780 Td", "16 TL"]
    for indice, linea in enumerate(lineas):
        if indice == 0:
            contenido.append("/F1 14 Tf")
        texto = _esc_pdf(str(linea))
        contenido.append(f"({texto}) Tj")
        contenido.append("T*")
        if indice == 0:
            contenido.append("/F1 11 Tf")
    contenido.append("ET")
    flujo = "\n".join(contenido).encode("latin-1", "replace")
    objetos = []
    objetos.append(b"<< /Type /Catalog /Pages 2 0 R >>")
    objetos.append(b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>")
    objetos.append(b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] "
                   b"/Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>")
    objetos.append(b"<< /Length " + str(len(flujo)).encode() + b" >>\nstream\n"
                   + flujo + b"\nendstream")
    objetos.append(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>")
    salida = bytearray(b"%PDF-1.4\n")
    offsets = []
    for numero, objeto in enumerate(objetos, 1):
        offsets.append(len(salida))
        salida += str(numero).encode() + b" 0 obj\n" + objeto + b"\nendobj\n"
    inicio_xref = len(salida)
    salida += b"xref\n0 " + str(len(objetos) + 1).encode() + b"\n"
    salida += b"0000000000 65535 f \n"
    for offset in offsets:
        salida += ("%010d 00000 n \n" % offset).encode()
    salida += (b"trailer\n<< /Size " + str(len(objetos) + 1).encode()
               + b" /Root 1 0 R >>\nstartxref\n" + str(inicio_xref).encode() + b"\n%%EOF")
    with open(destino, "wb") as f:
        f.write(bytes(salida))
    return True


def _generar_pdf_banco(destino, datos):
    """Crea un PDF con los datos bancarios usando PyMuPDF."""
    lineas = ["DATOS BANCARIOS DEL PROVEEDOR", ""]
    for clave, etiqueta in (("titular", "Titular de la cuenta"),
                            ("rut", "RUT empresa"),
                            ("banco", "Banco"),
                            ("tipo_cuenta", "Tipo de cuenta"),
                            ("numero_cuenta", "Numero de cuenta"),
                            ("sucursal", "Sucursal"),
                            ("email", "Correo de aviso"),
                            ("telefono", "Telefono"),
                            ("representante", "Representante legal"),
                            ("rut_representante", "RUT representante")):
        valor = str(datos.get(clave) or "").strip()
        if valor:
            lineas.append(f"{etiqueta}: {valor}")
    try:
        import fitz
    except Exception:
        return _pdf_simple(lineas, destino)

    try:
        documento = fitz.open()
        pagina = documento.new_page()
        y = 80
        for indice, linea in enumerate(lineas):
            tamano = 14 if indice == 0 else 11
            pagina.insert_text((60, y), linea, fontsize=tamano, fontname="helv")
            y += 24 if indice == 0 else 18
        documento.save(destino)
        documento.close()
        return True
    except Exception as e:
        print(f"   [PORTAL] PyMuPDF no disponible ({e}); uso el generador simple")
        try:
            return _pdf_simple(lineas, destino)
        except Exception as e2:
            print(f"   [PORTAL] no se pudo generar el PDF bancario: {e2}")
            return False


def _leer_archivo_multipart(cuerpo, tipo_contenido):
    """Extrae (nombre, bytes) del primer archivo de un formulario multipart."""
    coincidencia = re.search(r"boundary=([^;]+)", tipo_contenido or "")
    if not coincidencia:
        return "", b""
    separador = ("--" + coincidencia.group(1).strip('"')).encode()
    for parte in cuerpo.split(separador):
        if b"filename=" not in parte:
            continue
        cabecera, _, contenido = parte.partition(b"\r\n\r\n")
        busqueda = re.search(rb'filename="([^"]*)"', cabecera)
        nombre = busqueda.group(1).decode("utf-8", "ignore") if busqueda else ""
        return nombre, contenido.rstrip(b"\r\n-").rstrip(b"\r\n")
    return "", b""


def _leer_datos_informe(carpeta):
    try:
        with open(os.path.join(carpeta, "datos_informe.json"), encoding="utf-8") as f:
            return json.load(f) or {}
    except Exception:
        return {}


def _pagina(proyecto, aviso=""):
    token = _token(proyecto["_codigo"])
    carpeta = proyecto["_carpeta"]
    archivos = _archivos(carpeta)
    adjuntos = _adjuntos(carpeta)
    if portal_ui is None:
        return "<h1>Panel no disponible</h1><p>Falta portal_ui.py en la imagen.</p>"
    return portal_ui.pagina(
        proyecto=proyecto,
        token=token,
        archivos=archivos,
        adjuntos=adjuntos,
        aviso=aviso,
        hay_logo=os.path.isfile(RUTA_LOGO),
        logo_url=f"/p/{token}/logo",
        doc1_marca=_estado_analisis(carpeta).get("doc1", 0),
        cotizacion=_leer_cotizacion(carpeta),
        # el KPI de oferta se calcula igual que la cotización
        oferta_vigente=_monto_recomendado(proyecto),
        datos_informe=_leer_datos_informe(carpeta),
        escaneo=_estado_escaneo(),
    )


class Manejador(BaseHTTPRequestHandler):
    server_version = "LicitaiaPortal/2.0"

    def log_message(self, formato, *args):
        sys.stdout.write("%s - %s\n" % (self.address_string(), formato % args))

    def _enviar(self, codigo, cuerpo, tipo="text/html; charset=utf-8", extra=None):
        if isinstance(cuerpo, str):
            cuerpo = cuerpo.encode("utf-8")
        self.send_response(codigo)
        self.send_header("Content-Type", tipo)
        self.send_header("Content-Length", str(len(cuerpo)))
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        for clave, valor in (extra or {}).items():
            self.send_header(clave, valor)
        self.end_headers()
        self.wfile.write(cuerpo)

    def _redirigir(self, destino):
        self.send_response(303)
        self.send_header("Location", destino)
        self.send_header("Content-Length", "0")
        self.end_headers()

    def _buscar(self, token):
        proyecto = _proyectos().get(token)
        if not proyecto:
            _proyectos(recargar=True)
            proyecto = _proyectos().get(token)
        return proyecto

    def do_GET(self):
        try:
            return self._do_get_interno()
        except Exception as e:
            import traceback
            traceback.print_exc()
            self._enviar(500, f"<h1>Error en la vista</h1><pre>{e}</pre>")

    def _do_get_interno(self):
        ruta = self.path.split("?")[0]
        consulta = self.path.split("?")[1] if "?" in self.path else ""
        partes = [p for p in ruta.split("/") if p]

        if ruta in ("/salud", "/"):
            datos = {"servicio": "licitaia-portal", "estado": "ok", "version": "2.3",
                     "version_agente": _version_agente(),
                     "escaneo": _estado_escaneo(),
                     "ia_principal": os.getenv("IA_MODELO", ""),
                     "ia_premium": os.getenv("IA_PREMIUM_MODELO", ""),
                     "proyectos": len(_proyectos()), "carpeta": ENTREGABLES, "plan": PLAN_COMERCIAL}
            return self._enviar(200, json.dumps(datos, ensure_ascii=False), "application/json")

        if len(partes) >= 2 and partes[0] == "p":
            token = partes[1]
            proyecto = self._buscar(token)
            if not proyecto:
                return self._enviar(404, "<h1>Enlace no válido</h1>"
                                         "<p>El proyecto no existe o el enlace fue revocado.</p>")

            if len(partes) == 4 and partes[2] == "docu":
                if portal_ui is None:
                    return self._enviar(500, "<h1>UI no disponible</h1>")
                datos = _leer_datos_informe(proyecto["_carpeta"])
                nombre_doc = os.path.basename(unquote(partes[3]))
                titulo = portal_ui.nombre_legible(nombre_doc)
                if nombre_doc.upper().startswith("DOC3"):
                    valores_fin = _valores_planilla(proyecto)
                    costo_fin = int(valores_fin.get("costo") or 0)
                    filas_fin = portal_ui.calcular_escenarios(
                        valores_fin["presupuesto"], valores_fin["iva"], costo_fin,
                        [(u"Competitivo", valores_fin["pct1"]),
                         (u"Recomendado", valores_fin["pct2"]),
                         (u"Conservador", valores_fin["pct3"])])
                    return self._enviar(200, portal_ui.informe_financiero_html(
                        proyecto, valores_fin, filas_fin,
                        elegido=str(valores_fin.get("escenario_cotizacion") or "recomendado"),
                        monto_cotizacion=_monto_recomendado(proyecto),
                        logo_url=f"/p/{partes[1]}/logo",
                        hay_logo=os.path.isfile(RUTA_LOGO),
                        estudio=(datos.get("informes") or {}).get(
                            "estudio_financiero_escenarios")), "text/html; charset=utf-8")
                html_doc = portal_ui.documento_html(
                    titulo, datos,
                    logo_url=f"/p/{partes[1]}/logo",
                    hay_logo=os.path.isfile(RUTA_LOGO),
                    meta_extra=str(proyecto.get("organismo") or ""))
                return self._enviar(200, html_doc, "text/html; charset=utf-8")

            if len(partes) == 3 and partes[2] == "historial":
                if portal_ui is None:
                    return self._enviar(500, "<h1>UI no disponible</h1>")
                filas = []
                for token_proy, datos_proy in _proyectos().items():
                    carpeta_proy = datos_proy.get("_carpeta") or ""
                    cot = _leer_cotizacion(carpeta_proy)
                    presupuesto = int(datos_proy.get("presupuesto_clp") or 0)
                    monto = int(cot.get("monto") or datos_proy.get("oferta_bruta_clp") or 0)
                    costo = _solo_digitos(cot.get("costo") or 0)
                    neto = int(round(monto / 1.19)) if monto else 0
                    ganancia = (neto - costo) if costo else 0
                    margen = (ganancia / neto * 100) if (neto and costo) else None
                    filas.append({
                        "codigo": datos_proy.get("codigo") or datos_proy.get("_codigo") or "",
                        "nombre": datos_proy.get("nombre") or "",
                        "organismo": datos_proy.get("organismo") or "",
                        "generado": datos_proy.get("generado") or "",
                        "presupuesto": presupuesto,
                        "monto": monto,
                        "pct": (monto / presupuesto * 100) if presupuesto else 0,
                        "costo": costo,
                        "ganancia": ganancia,
                        "margen": margen,
                        "token": token_proy,
                    })
                filas.sort(key=lambda f: str(f.get("generado") or ""), reverse=True)
                total = len(filas)
                suma_presu = sum(f["presupuesto"] for f in filas)
                suma_ofert = sum(f["monto"] for f in filas)
                margenes = [f["margen"] for f in filas if isinstance(f["margen"], (int, float))]
                resumen = {
                    "total": total,
                    "presupuesto": suma_presu,
                    "ofertado": suma_ofert,
                    "promedio": int(suma_ofert / total) if total else 0,
                    "margen": (f"{sum(margenes) / len(margenes):.1f}%" if margenes else "—"),
                }
                return self._enviar(200, portal_ui.historial_html(
                    proyecto, partes[1], filas, resumen), "text/html; charset=utf-8")

            if len(partes) == 3 and partes[2] == "banco":
                if portal_ui is None:
                    return self._enviar(500, "<h1>UI no disponible</h1>")
                carpeta_proy = proyecto["_carpeta"]
                adjuntos = [a["nombre"] for a in _archivos(carpeta_proy)
                            if "banco" in a["nombre"].lower()]
                return self._enviar(200, portal_ui.banco_html(
                    proyecto, partes[1], _leer_banco(), "",
                    hay_certificado=bool(_ruta_certificado()),
                    adjuntos=adjuntos), "text/html; charset=utf-8")

            if len(partes) == 3 and partes[2] == "certificado-banco":
                ruta_cert = _ruta_certificado()
                if not ruta_cert:
                    return self._enviar(404, "<h1>Sin certificado cargado</h1>")
                with open(ruta_cert, "rb") as f:
                    contenido_cert = f.read()
                extension = os.path.splitext(ruta_cert)[1].lower()
                tipos = {".pdf": "application/pdf", ".png": "image/png",
                         ".jpg": "image/jpeg", ".jpeg": "image/jpeg"}
                self.send_response(200)
                self.send_header("Content-Type", tipos.get(extension, "application/octet-stream"))
                self.send_header("Content-Length", str(len(contenido_cert)))
                self.send_header("Content-Disposition",
                                 f'inline; filename="certificado{extension}"')
                self.end_headers()
                self.wfile.write(contenido_cert)
                return

            if len(partes) == 3 and partes[2] == "planilla":
                if portal_ui is None:
                    return self._enviar(500, "<h1>UI no disponible</h1>")
                valores = _valores_planilla(proyecto)
                costo_desglose_get = (valores["horas"] * valores["valor_hora"]
                                      + valores["cloud"] + valores["gestion"])
                costo = costo_desglose_get if costo_desglose_get > 0 else int(
                    valores.get("costo") or 0)
                valores["costo"] = costo
                filas = portal_ui.calcular_escenarios(
                    valores["presupuesto"], valores["iva"], costo,
                    [(u"Competitivo", valores["pct1"]),
                     (u"Recomendado", valores["pct2"]),
                     (u"Conservador", valores["pct3"])])
                sens = _sensibilidad(valores["presupuesto"], valores["iva"], costo,
                                     valores["pct1"] - 0.08, min(0.99, valores["pct3"] + 0.10))
                enlace = (f"/p/{partes[1]}/f/Planilla_Simulada.xlsx"
                          if os.path.isfile(os.path.join(proyecto["_carpeta"],
                                                         "Planilla_Simulada.xlsx")) else "")
                return self._enviar(200, portal_ui.planilla_html(
                    proyecto, partes[1], valores, filas, enlace_excel=enlace,
                    sensibilidad=sens), "text/html; charset=utf-8")

            if len(partes) == 3 and partes[2] == "simulador":
                if portal_ui is None:
                    return self._enviar(500, "<h1>UI no disponible</h1>")
                valores = _valores_simulador(proyecto)
                return self._enviar(200, portal_ui.simulador_html(
                    proyecto, partes[1], valores), "text/html; charset=utf-8")

            if len(partes) == 3 and partes[2] == "cotizacion":
                datos = _leer_cotizacion(proyecto["_carpeta"])
                estado_cot = _estado_economico(proyecto)
                datos["monto"] = estado_cot["monto"]
                datos["tope_excedido"] = estado_cot["tope_excedido"]
                datos["presupuesto"] = estado_cot["presupuesto"]
                datos["monto_pedido"] = estado_cot["monto_pedido"]
                if portal_ui is None:
                    return self._enviar(500, "<h1>UI no disponible</h1>")
                html_cot = portal_ui.cotizacion_html(
                    proyecto, partes[1], datos,
                    hay_logo=os.path.isfile(RUTA_LOGO),
                    logo_url=f"/p/{partes[1]}/logo",
                    cot=datos,
                    informes=(_leer_datos_informe(proyecto["_carpeta"]).get("informes") or {}))
                return self._enviar(200, html_cot, "text/html; charset=utf-8")

            if len(partes) == 3 and partes[2] == "logo":
                if not os.path.isfile(RUTA_LOGO):
                    return self._enviar(404, "<h1>Sin logo</h1>")
                with open(RUTA_LOGO, "rb") as f:
                    datos = f.read()
                tipo = "image/png" if RUTA_LOGO.lower().endswith(".png") else "image/jpeg"
                return self._enviar(200, datos, tipo, {"Cache-Control": "no-cache"})

            if len(partes) == 3 and partes[2] == "estado":
                datos = _estado_analisis(proyecto["_carpeta"])
                return self._enviar(200, json.dumps(datos, ensure_ascii=False),
                                    "application/json")

            if len(partes) == 3 and partes[2] == "zip":
                if not _doc2_actualizado(proyecto["_carpeta"]):
                    _sellar_doc2(proyecto["_carpeta"], proyecto)
                datos = _zip_proyecto(proyecto["_carpeta"])
                nombre = f"{proyecto['_codigo']}.zip"
                return self._enviar(200, datos, "application/zip",
                                    {"Content-Disposition": f'attachment; filename="{nombre}"'})

            if len(partes) == 4 and partes[2] in ("ver", "va"):
                seguro = os.path.basename(unquote(partes[3]))
                base = proyecto["_carpeta"] if partes[2] == "ver" else os.path.join(
                    proyecto["_carpeta"], "adjuntos")
                ruta_archivo = os.path.join(base, seguro)
                if not os.path.isfile(ruta_archivo):
                    return self._enviar(404, "<h1>Archivo no encontrado</h1>")
                contenido, es_html = (portal_ui.vista_archivo(ruta_archivo, seguro)
                                     if portal_ui else (None, False))
                if contenido is None:
                    with open(ruta_archivo, "rb") as f:
                        datos = f.read()
                    return self._enviar(200, datos, "application/pdf",
                                        {"Content-Disposition": f'inline; filename="{seguro}"'})
                marco = ("<!DOCTYPE html><html lang='es'><head><meta charset='utf-8'>"
                         "<meta name='viewport' content='width=device-width,initial-scale=1'>"
                         f"<title>{seguro}</title><style>body{{margin:0;padding:20px;"
                         "font-family:-apple-system,'Segoe UI',Roboto,sans-serif;font-size:14px;"
                         "color:#1c2536;line-height:1.55}}table{{border-collapse:collapse;width:100%}}"
                         "th,td{{border:1px solid #e3e7ee;padding:6px 8px;font-size:13px}}"
                         "th{{background:#f7f9fc;text-align:left}}h3{{color:#12213a}}"
                         "h4{{color:#1e3a5f}}pre{{white-space:pre-wrap}}"
                         "caption{{text-align:left;font-weight:700;color:#5b6674;padding:6px 0}}"
                         "</style></head><body>"
                         f"{contenido}</body></html>")
                return self._enviar(200, marco, "text/html; charset=utf-8")

            if len(partes) == 4 and partes[2] in ("f", "a"):
                seguro = os.path.basename(unquote(partes[3]))
                base = proyecto["_carpeta"] if partes[2] == "f" else os.path.join(
                    proyecto["_carpeta"], "adjuntos")
                ruta_archivo = os.path.join(base, seguro)
                if not os.path.isfile(ruta_archivo):
                    return self._enviar(404, "<h1>Archivo no encontrado</h1>")
                with open(ruta_archivo, "rb") as f:
                    datos = f.read()
                if (partes[2] == "f" and seguro.upper().startswith("DOC2")
                        and not _doc2_actualizado(proyecto["_carpeta"])):
                    _sellar_doc2(proyecto["_carpeta"], proyecto)
                    if not os.path.isfile(ruta_archivo):
                        return self._enviar(404, "<h1>Archivo no encontrado</h1>")
                tipo = "application/pdf" if seguro.lower().endswith(".pdf") else "application/octet-stream"
                return self._enviar(200, datos, tipo,
                                    {"Content-Disposition": f'attachment; filename="{seguro}"'})

            aviso = ""
            if "subido=" in consulta:
                aviso = '<div class="ok">Anexos recibidos correctamente.</div>'
            if "run=1" in consulta:
                aviso = ('<div class="ok">Reproceso iniciado. En unos minutos el informe '
                         'estará actualizado en esta misma página.</div>')
            return self._enviar(200, _pagina(proyecto, aviso))

        return self._enviar(404, "<h1>No encontrado</h1>")

    def do_POST(self):
        try:
            return self._do_post_interno()
        except Exception as e:
            import traceback
            traceback.print_exc()
            self._enviar(500, f"<h1>Error al procesar</h1><pre>{e}</pre>")

    def _do_post_interno(self):
        ruta = self.path.split("?")[0]
        partes = [p for p in ruta.split("/") if p]
        permitidas = ("subir", "reprocesar", "logo", "cotizacion", "simular", "planilla")
        es_banco_3 = len(partes) == 3 and partes[0] == "p" and partes[2] == "banco"
        es_banco_4 = len(partes) == 4 and partes[0] == "p" and partes[2] == "banco"
        if not ((len(partes) == 3 and partes[0] == "p" and partes[2] in permitidas)
                or es_banco_3 or es_banco_4):
            return self._enviar(404, "<h1>No encontrado</h1>")
        proyecto = self._buscar(partes[1])
        if not proyecto:
            return self._enviar(404, "<h1>Enlace no válido</h1>")

        carpeta = proyecto["_carpeta"]
        codigo = proyecto["_codigo"]

        if partes[2] == "banco":
            # subir: /p/<token>/banco/archivo  (multipart)
            if len(partes) == 4 and partes[3] == "archivo":
                tipo = self.headers.get("Content-Type") or ""
                largo = int(self.headers.get("Content-Length") or 0)
                if largo <= 0 or largo > 20 * 1024 * 1024:
                    return self._enviar(413, "<h1>Archivo demasiado grande</h1>")
                cuerpo = self.rfile.read(largo)
                nombre, contenido = _leer_archivo_multipart(cuerpo, tipo)
                if not contenido:
                    return self._redirigir(f"/p/{partes[1]}/banco")
                extension = os.path.splitext(nombre)[1].lower() or ".pdf"
                if extension not in (".pdf", ".png", ".jpg", ".jpeg"):
                    return self._enviar(400, "<h1>Formato no permitido (PDF, PNG o JPG)</h1>")
                os.makedirs(CARPETA_BANCO, exist_ok=True)
                for viejo_ext in (".pdf", ".png", ".jpg", ".jpeg"):
                    ruta_vieja = os.path.join(CARPETA_BANCO, "certificado" + viejo_ext)
                    if os.path.isfile(ruta_vieja):
                        os.remove(ruta_vieja)
                destino = os.path.join(CARPETA_BANCO, "certificado" + extension)
                with open(destino, "wb") as f:
                    f.write(contenido)
                print(f"   [PORTAL] certificado bancario guardado: {destino} "
                      f"({len(contenido)} bytes)")
                return self._redirigir(f"/p/{partes[1]}/banco")

            # adjuntar: /p/<token>/banco/adjuntar
            if len(partes) == 4 and partes[3] == "adjuntar":
                carpeta_proy = proyecto["_carpeta"]
                adjuntos_dir = os.path.join(carpeta_proy, "adjuntos")
                os.makedirs(adjuntos_dir, exist_ok=True)
                datos_banco = _leer_banco()
                destino_pdf = os.path.join(adjuntos_dir, "Datos_Bancarios_Proveedor.pdf")
                generado = _generar_pdf_banco(destino_pdf, datos_banco)
                certificado = _ruta_certificado()
                if certificado:
                    extension = os.path.splitext(certificado)[1].lower()
                    shutil.copyfile(certificado,
                                    os.path.join(adjuntos_dir,
                                                 "Certificado_Bancario" + extension))
                print(f"   [PORTAL] banco adjuntado al proyecto {codigo}: pdf={generado} "
                      f"certificado={bool(certificado)}")
                return self._redirigir(f"/p/{partes[1]}/banco")

            # guardar datos: /p/<token>/banco
            largo = int(self.headers.get("Content-Length") or 0)
            if largo <= 0 or largo > 512 * 1024:
                return self._enviar(413, "<h1>Datos inválidos</h1>")
            from urllib.parse import parse_qs
            campos = parse_qs(self.rfile.read(largo).decode("utf-8", "ignore"))
            datos_banco = _leer_banco()
            for clave in ("titular", "rut", "banco", "tipo_cuenta", "numero_cuenta",
                          "sucursal", "email", "telefono", "representante",
                          "rut_representante"):
                if clave in campos:
                    datos_banco[clave] = (campos.get(clave) or [""])[0].strip()
            if _guardar_banco(datos_banco):
                print(f"   [PORTAL] datos bancarios actualizados ({codigo})")
            return self._redirigir(f"/p/{partes[1]}/banco")

        if partes[2] == "planilla":
            import re as _re_reset
            if _re_reset.search(r"(^|&)reset=1", self.path.split("?")[1] if "?" in self.path else ""):
                try:
                    ruta_cot = _ruta_cotizacion(carpeta)
                    if os.path.isfile(ruta_cot):
                        os.remove(ruta_cot)
                    print(f"   [PORTAL] planilla {codigo}: valores restablecidos del documento")
                except Exception as e_reset:
                    print(f"   [PORTAL] no se pudo restablecer: {e_reset}")
                return self._redirigir(f"/p/{partes[1]}/planilla")

            largo = int(self.headers.get("Content-Length") or 0)
            if largo <= 0 or largo > 512 * 1024:
                return self._enviar(413, "<h1>Datos inválidos</h1>")
            from urllib.parse import parse_qs
            campos = parse_qs(self.rfile.read(largo).decode("utf-8", "ignore"))

            def _num(clave, defecto=0):
                crudo = (campos.get(clave) or [""])[0]
                try:
                    return float(str(crudo).replace(".", "").replace(",", ".") or defecto)
                except Exception:
                    return float(defecto)

            def _pct(clave, defecto):
                v = _num(clave, defecto * 100) or (defecto * 100)
                return v / 100.0 if v > 1.5 else v

            # boton "poner costos en cero"
            accion_previa = str((campos.get("accion") or [""])[0]).lower()
            if accion_previa == "cero_costos":
                try:
                    cot_cero = _leer_cotizacion(carpeta)
                    cot_cero.update({"horas": 0, "valor_hora": 0, "cloud": 0,
                                     "gestion": 0, "costo": 0})
                    _guardar_cotizacion(carpeta, cot_cero)
                    print(f"   [PORTAL] planilla {codigo}: costos en cero")
                except Exception as e_cero:
                    print(f"   [PORTAL] no se pudo limpiar costos: {e_cero}")
                return self._redirigir(f"/p/{partes[1]}/planilla")

            crudos = {c: _num(c, 0) for c in ("pct1", "pct2", "pct3")}
            montos_libres = [_solo_digitos((campos.get(f"monto{i}") or [""])[0], 0)
                             for i in (1, 2, 3)]
            anteriores = _valores_planilla(proyecto)
            for c, defecto in (("pct1", anteriores["pct1"]), ("pct2", anteriores["pct2"]),
                               ("pct3", anteriores["pct3"])):
                if crudos[c] <= 0:
                    crudos[c] = defecto * 100
            invalidos = [c for c, v in crudos.items() if not (1 <= v <= 100)]
            if not invalidos:
                _v = [crudos["pct1"] / 100.0, crudos["pct2"] / 100.0, crudos["pct3"] / 100.0]
                if not _pcts_coherentes(*_v):
                    invalidos = ["orden"]
            if invalidos:
                valores_prev = _valores_planilla(proyecto)
                costo_prev = (valores_prev["horas"] * valores_prev["valor_hora"]
                              + valores_prev["cloud"] + valores_prev["gestion"])
                filas_prev = portal_ui.calcular_escenarios(
                    valores_prev["presupuesto"], valores_prev["iva"], costo_prev,
                    [(u"Competitivo", valores_prev["pct1"]),
                     (u"Recomendado", valores_prev["pct2"]),
                     (u"Conservador", valores_prev["pct3"])])
                if invalidos == ["orden"]:
                    aviso = ("Los escenarios deben ir en orden ascendente y con al menos 3 puntos "
                             "de diferencia (por ejemplo 78, 80, 85). No se guardó nada.")
                else:
                    aviso = ("El porcentaje debe estar entre 1 y 100. Corrige los campos marcados "
                             "y vuelve a guardar (no se guardó nada).")
                return self._enviar(200, portal_ui.planilla_html(
                    proyecto, partes[1], valores_prev, filas_prev, mensaje=aviso,
                    sensibilidad=_sensibilidad(valores_prev["presupuesto"], valores_prev["iva"],
                                               costo_prev, valores_prev["pct1"] - 0.08,
                                               min(0.99, valores_prev["pct3"] + 0.10))),
                    "text/html; charset=utf-8")

            anteriores_post = _valores_planilla(proyecto)
            valores = {
                "presupuesto": _solo_digitos((campos.get("presupuesto") or ["0"])[0],
                                             anteriores_post["presupuesto"]),
                "iva": (lambda v: v / 100.0 if v > 1 else v)(_num("iva", 19) or 19),
                "costo": _solo_digitos((campos.get("costo") or ["0"])[0],
                                       anteriores_post["costo"]),
                "horas": _solo_digitos((campos.get("horas") or ["0"])[0],
                                       anteriores_post.get("horas") or 0),
                "valor_hora": _solo_digitos((campos.get("valor_hora") or ["0"])[0],
                                            anteriores_post.get("valor_hora") or 0),
                "cloud": _solo_digitos((campos.get("cloud") or ["0"])[0],
                                       anteriores_post.get("cloud") or 0),
                "gestion": _solo_digitos((campos.get("gestion") or ["0"])[0],
                                         anteriores_post.get("gestion") or 0),
                "neto": _solo_digitos((campos.get("neto") or ["0"])[0],
                                      anteriores_post.get("neto") or 0),
                "margen_objetivo": (lambda v: v / 100.0 if v > 1 else v)(
                    _num("margen_objetivo", 35) or 35),
                "pct1": round(crudos["pct1"] / 100.0, 4),
                "pct2": round(crudos["pct2"] / 100.0, 4),
                "pct3": round(crudos["pct3"] / 100.0, 4),
            }
            costo_desglose_post = (valores["horas"] * valores["valor_hora"]
                                   + valores["cloud"] + valores["gestion"])
            if costo_desglose_post > 0:
                costo = costo_desglose_post
            else:
                costo = _solo_digitos((campos.get("costo") or ["0"])[0],
                                      anteriores_post["costo"]) or anteriores_post["costo"]
            # los escenarios salen del presupuesto por los porcentajes del motor
            if False and any(m > 0 for m in montos_libres):
                filas = []
                for pos, (nombre_esc, monto_bruto) in enumerate(
                        zip((u"Competitivo", u"Recomendado", u"Conservador"), montos_libres)):
                    bruto = monto_bruto or int(round(valores["presupuesto"]
                                                     * (0.78, 0.80, 0.85)[pos]))
                    neto = int(round(bruto / (1 + valores["iva"]))) if (1 + valores["iva"]) else 0
                    iva_m = bruto - neto
                    ganancia = neto - costo
                    margen = (ganancia / neto * 100) if neto else 0
                    roi = (ganancia / costo * 100) if costo else 0
                    pct = (bruto / valores["presupuesto"]) if valores["presupuesto"] else 0
                    filas.append({"escenario": nombre_esc, "pct": pct, "bruto": bruto,
                                  "neto": neto, "iva": iva_m, "costo": costo,
                                  "ganancia": ganancia, "margen": margen, "roi": roi})
                for pos, clave in enumerate(("pct1", "pct2", "pct3")):
                    valores[clave] = round(filas[pos]["pct"], 4)
            else:
                filas = portal_ui.calcular_escenarios(
                    valores["presupuesto"], valores["iva"], costo,
                    [(u"Competitivo", valores["pct1"]),
                     (u"Recomendado", valores["pct2"]),
                     (u"Conservador", valores["pct3"])])
            try:
                # la cotización toma el monto del escenario recomendado
                cot = _leer_cotizacion(carpeta)
                accion = str((campos.get("accion") or [""])[0]).lower()
                if accion == "mi_precio":
                    elegido = "mi_precio"
                elif accion == "opcion":
                    elegido = str((campos.get("escenario_cotizacion")
                                   or ["recomendado"])[0]).lower()
                else:
                    elegido = str((campos.get("escenario_cotizacion")
                                   or ["recomendado"])[0]).lower()
                if elegido not in ("competitivo", "recomendado", "conservador", "mi_precio"):
                    elegido = "recomendado"
                if elegido == "mi_precio":
                    margen_v = float(valores.get("margen_objetivo") or 0.35)
                    neto_escrito = int(valores.get("neto") or 0)
                    if neto_escrito > 0:
                        neto_final = neto_escrito
                    elif 0 < margen_v < 1 and costo > 0:
                        neto_final = int(round(costo / (1 - margen_v)))
                    else:
                        neto_final = costo
                    valores["neto"] = neto_final
                    monto_final = int(round(neto_final * (1 + valores["iva"])))
                else:
                    indice = {"competitivo": 0, "recomendado": 1, "conservador": 2}[elegido]
                    monto_final = filas[indice]["bruto"]
                cot.update({
                    "monto": monto_final,
                    "neto": valores["neto"],
                    "margen_objetivo": valores["margen_objetivo"],
                    "monto_competitivo": filas[0]["bruto"],
                    "monto_recomendado": filas[1]["bruto"],
                    "monto_conservador": filas[2]["bruto"],
                    "escenario_cotizacion": elegido,
                    "presupuesto": valores["presupuesto"],
                    "iva": valores["iva"],
                    "pct1": valores["pct1"],
                    "pct2": valores["pct2"],
                    "pct3": valores["pct3"],
                    "costo": costo,
                })
                _guardar_cotizacion(carpeta, cot)
                _sellar_doc2(carpeta, proyecto)
                print(f"   [PORTAL] planilla {codigo}: monto recomendado "
                      f"{filas[1]['bruto']} y cotizacion actualizada")
            except Exception as e_plan:
                print(f"   [PORTAL] error guardando la cotización: {e_plan}")
            # La planilla Excel va aparte: si falla, el monto ya quedó guardado.
            try:
                destino = os.path.join(carpeta, "Planilla_Simulada.xlsx")
                portal_ui.escribir_xlsx_simulado(destino, {
                    "presupuesto": valores["presupuesto"],
                    "iva": valores["iva"],
                    "horas": valores["horas"],
                    "valor_hora": valores["valor_hora"],
                    "cloud": valores["cloud"],
                    "gestion": valores["gestion"],
                    "costo": costo}, filas)
            except Exception as e_xls:
                print(f"   [PORTAL] no se pudo escribir la planilla: {e_xls}")
            sens = _sensibilidad(valores["presupuesto"], valores["iva"], costo,
                                 valores["pct1"] - 0.08, min(0.99, valores["pct3"] + 0.10))
            html_plan = portal_ui.planilla_html(
                proyecto, partes[1], valores, filas,
                mensaje="Planilla recalculada. La cotización formal ya tiene el nuevo monto.",
                enlace_excel=f"/p/{partes[1]}/f/Planilla_Simulada.xlsx",
                sensibilidad=sens)
            return self._enviar(200, html_plan, "text/html; charset=utf-8")

        if partes[2] == "simular":
            largo = int(self.headers.get("Content-Length") or 0)
            if largo <= 0 or largo > 512 * 1024:
                return self._enviar(413, "<h1>Datos inválidos</h1>")
            from urllib.parse import parse_qs
            campos = parse_qs(self.rfile.read(largo).decode("utf-8", "ignore"))
            valores = {}
            for clave in ("presupuesto", "iva", "costo", "pct1", "pct2", "pct3"):
                crudo = (campos.get(clave) or [""])[0]
                try:
                    valores[clave] = float(str(crudo).replace(".", "").replace(",", ".") or 0)
                except Exception:
                    valores[clave] = 0
            for clave in ("pct1", "pct2", "pct3"):
                if valores[clave] > 1.5:
                    valores[clave] = valores[clave] / 100.0
            if valores.get("iva", 0) > 1:
                valores["iva"] = valores["iva"] / 100.0
            pcts = [(u"Escenario 1", valores.get("pct1") or 0.78),
                    (u"Escenario 2", valores.get("pct2") or 0.80),
                    (u"Escenario 3", valores.get("pct3") or 0.85)]
            filas = portal_ui.calcular_escenarios(
                valores.get("presupuesto"), valores.get("iva") or 0.19,
                valores.get("costo"), pcts)
            destino = os.path.join(carpeta, "Planilla_Simulada.xlsx")
            try:
                portal_ui.escribir_xlsx_simulado(destino, valores, filas)
                print(f"   [PORTAL] planilla simulada {codigo}: "
                      f"{int(valores.get('presupuesto') or 0)}")
            except Exception as e_xls:
                print(f"   [PORTAL] no se pudo escribir la planilla: {e_xls}")
            enlace = f"/p/{partes[1]}/f/Planilla_Simulada.xlsx"
            html_sim = portal_ui.simulador_html(
                proyecto, partes[1], valores, filas,
                mensaje="Simulación recalculada y Excel generado.",
                enlace_excel=enlace)
            return self._enviar(200, html_sim, "text/html; charset=utf-8")

        if partes[2] == "cotizacion":
            largo = int(self.headers.get("Content-Length") or 0)
            if largo <= 0 or largo > 1024 * 1024:
                return self._enviar(413, "<h1>Datos demasiado grandes</h1>")
            cuerpo = self.rfile.read(largo).decode("utf-8", "ignore")
            from urllib.parse import parse_qs
            campos = parse_qs(cuerpo)
            datos = {clave: (valores[0] if valores else "")
                     for clave, valores in campos.items()}
            try:
                datos["monto"] = int(str(datos.get("monto") or "0").replace(".", "").strip() or 0)
            except Exception:
                datos["monto"] = 0
            # El monto escrito a mano manda: se recalcula el neto y los
            # porcentajes para que la planilla y el Word digan lo mismo.
            if datos["monto"] > 0:
                try:
                    estado_previo = _estado_economico(proyecto)
                    tope = int(estado_previo["presupuesto"] or 0)
                    if tope and datos["monto"] > tope:
                        # Sobre el presupuesto oficial no se puede ofertar: se avisa
                        datos["monto_rechazado"] = datos["monto"]
                        datos["monto"] = estado_previo["monto"]
                        print(f"   [PORTAL] monto {datos['monto_rechazado']} sobre el tope "
                              f"{tope}: se mantiene {datos['monto']}")
                    elif tope:
                        p1, p2, p3 = _acomodar_pcts(
                            estado_previo["pct1"],
                            datos["monto"] / float(tope),
                            estado_previo["pct3"])
                        datos["pct1"], datos["pct2"], datos["pct3"] = p1, p2, p3
                        datos["presupuesto"] = tope
                        datos["monto_rechazado"] = 0
                    datos["iva"] = estado_previo["iva"]
                    datos["neto"] = int(round(
                        datos["monto"] / (1 + estado_previo["iva"])))
                    datos["monto_recomendado"] = datos["monto"]
                except Exception as e_monto:
                    print(f"   [PORTAL] no se pudo recalcular el monto: {e_monto}")
            # bloque técnico editable
            tecnico = {
                "incluir": bool(str(datos.get("incluir_tecnico") or "").strip()),
                "alcance": str(datos.get("tec_alcance") or "").strip(),
                "arquitectura": str(datos.get("tec_arquitectura") or "").strip(),
                "metodologia": str(datos.get("tec_metodologia") or "").strip(),
                "entregables": str(datos.get("tec_entregables") or "").strip(),
                "sla": str(datos.get("tec_sla") or "").strip(),
                "garantia": str(datos.get("tec_garantia") or "").strip(),
            }
            for clave_tec in ("incluir_tecnico", "tec_alcance", "tec_arquitectura",
                              "tec_metodologia", "tec_entregables", "tec_sla",
                              "tec_garantia"):
                datos.pop(clave_tec, None)
            datos["tecnico"] = tecnico
            try:
                # se mezcla con lo guardado para no perder montos, costos ni escenarios
                existente = _leer_cotizacion(carpeta)
                existente.update(datos)
                _guardar_cotizacion(carpeta, existente)
                _sellar_doc2(carpeta, proyecto)
                print(f"   [PORTAL] cotización editada {codigo}: monto {datos.get('monto')} "
                      f"· tecnico {'sí' if tecnico['incluir'] else 'no'}")
            except Exception as e:
                print(f"   [PORTAL] error guardando cotización: {e}")
                return self._enviar(500, "<h1>No se pudo guardar</h1>")
            return self._redirigir(f"/p/{partes[1]}#cotizacion")

        if partes[2] == "logo":
            largo = int(self.headers.get("Content-Length") or 0)
            if largo <= 0 or largo > 5 * 1024 * 1024:
                return self._enviar(413, "<h1>Archivo demasiado grande (máx 5 MB)</h1>")
            cuerpo = self.rfile.read(largo)
            archivos = _leer_multipart(cuerpo, self.headers.get("Content-Type", ""))
            if not archivos:
                return self._enviar(400, "<h1>No se recibió el logo</h1>")
            nombre, datos = archivos[0]
            extension = os.path.splitext(nombre)[1].lower()
            if extension not in (".png", ".jpg", ".jpeg"):
                return self._enviar(400, "<h1>Formato no válido: usa PNG o JPG</h1>")
            try:
                os.makedirs(os.path.dirname(RUTA_LOGO) or ".", exist_ok=True)
                if os.path.exists(RUTA_LOGO):
                    try:
                        os.replace(RUTA_LOGO, RUTA_LOGO + ".anterior")
                    except Exception:
                        pass
                with open(RUTA_LOGO, "wb") as f:
                    f.write(datos)
                print(f"   [PORTAL] logo del cliente actualizado: {nombre} ({len(datos)} bytes)")
                # Regenerar los documentos con el logo nuevo. Con el escaneo apagado
                # NO se lanza el agente: subir un logo no debe gastar IA sin querer.
                if _estado_escaneo() == "desactivado":
                    print("   [PORTAL] escaneo apagado: el logo queda guardado y se aplicará "
                          "la próxima vez que corras el agente (no se gasta IA)")
                else:
                    try:
                        ok_repro, msg_repro = _lanzar_reproceso(codigo)
                        print(f"   [PORTAL] regenerando con el logo nuevo: {msg_repro}")
                    except Exception as e_repro:
                        print(f"   [PORTAL] no se pudo regenerar: {str(e_repro)[:70]}")
            except Exception as e:
                print(f"   [PORTAL] error guardando el logo: {e}")
                return self._enviar(500, "<h1>No se pudo guardar el logo</h1>")
            return self._redirigir(f"/p/{partes[1]}?logo=1")

        if partes[2] == "reprocesar":
            ok, mensaje = _lanzar_reproceso(codigo)
            print(f"   [PORTAL] reproceso {codigo}: {mensaje}")
            return self._redirigir(f"/p/{partes[1]}" + ("?run=1" if ok else ""))

        largo = int(self.headers.get("Content-Length") or 0)
        if largo <= 0 or largo > MAX_SUBIDA:
            return self._enviar(413, "<h1>Archivo demasiado grande</h1>")
        cuerpo = self.rfile.read(largo)
        archivos = _leer_multipart(cuerpo, self.headers.get("Content-Type", ""))
        if not archivos:
            return self._enviar(400, "<h1>No se recibió ningún archivo</h1>")

        destino = os.path.join(carpeta, "adjuntos")
        os.makedirs(destino, exist_ok=True)
        guardados = []
        for nombre, datos in archivos:
            try:
                ruta_final = os.path.join(destino, nombre)
                with open(ruta_final, "wb") as f:
                    f.write(datos)
                guardados.append(nombre)
                print(f"   [PORTAL] subido {codigo}: {nombre} ({len(datos)} bytes)")
            except Exception as e:
                print(f"   [PORTAL] error guardando {nombre}: {e}")

        manifest = _leer_manifest(carpeta)
        previos = manifest.get("anexos_subidos") or []
        manifest["anexos_subidos"] = sorted(set(previos + guardados))
        manifest["estado"] = "anexos_subidos"
        manifest["subido_en"] = datetime.now().strftime("%Y-%m-%d %H:%M")
        _guardar_manifest(carpeta, manifest)
        _cache["t"] = 0
        return self._redirigir(f"/p/{partes[1]}?subido={len(guardados)}")


def main():
    os.makedirs(ENTREGABLES, exist_ok=True)
    print(f"LICITAIA PORTAL v2 · carpeta: {ENTREGABLES}")
    print(f"LICITAIA PORTAL v2 · proyectos indexados: {len(_proyectos())}")
    print(f"LICITAIA PORTAL v2 · escuchando en 0.0.0.0:{PUERTO}"
          + (f" · URL base: {URL_BASE}" if URL_BASE else ""))
    servidor = ThreadingHTTPServer(("0.0.0.0", PUERTO), Manejador)
    try:
        servidor.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
