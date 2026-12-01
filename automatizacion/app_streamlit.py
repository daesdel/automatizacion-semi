#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FASE 4 - Interfaz web (Streamlit)
=================================

Dos modos de trabajo:

1. Carpeta local: el usuario indica una ruta (p. ej. Descargas\\Nueva carpeta (2))
   y la app ejecuta el pipeline directamente sobre esos archivos, sin subirlos.
2. Subida: cinco file_uploader; los archivos se guardan en `subidas/`.

En ambos casos se ejecutan las Fases 1, 2 y 5 y se ofrecen tres descargas.
La salida del proceso se lee en tiempo real (Popen + cola) para evitar
bloqueos de buffer en Windows.

Arranque:
    PYTHONPATH=/tmp/my_py python3 -m streamlit run automatizacion/app_streamlit.py
"""

import json
import os
import queue
import shutil
import subprocess
import sys
import threading
import time
from datetime import date, datetime
from pathlib import Path
from typing import Optional

import openpyxl
import streamlit as st

from asistente_freellm import disponible, preguntar


# Cabeceras que Pangolin inyecta cuando conoce al usuario.
_CABECERAS_PANGOLIN = (
    "remote-user", "remote-email", "remote-name", "remote-role",
    "x-pangolin-user", "x-forwarded-user", "x-forwarded-email",
)


def _pangolin_headers() -> dict:
    try:
        return {str(k).lower(): v for k, v in dict(st.context.headers).items()}
    except Exception:
        return {}


def _pangolin_user() -> Optional[str]:
    """Usuario autenticado según Pangolin, o None."""
    if os.getenv("PANGOLIN_AUTH", "auto").lower() == "off":
        return st.session_state.get("pangolin_user") or "local"
    headers = _pangolin_headers()
    for nombre in _CABECERAS_PANGOLIN:
        valor = headers.get(nombre)
        if valor:
            usuario = str(valor).strip()
            st.session_state.pangolin_user = usuario
            return usuario
    return st.session_state.get("pangolin_user")


def _pangolin_login_url() -> str:
    return os.getenv("PANGOLIN_LOGIN_URL", "https://freeapi.daesdel.es/oauth")


HERE = Path(__file__).resolve().parent
BASE = HERE.parent
MAIN = HERE / "main.py"
SUBIDAS = BASE / "subidas"
SALIDA = SUBIDAS / "resultados_app"

MIME_XLSX = ("application/vnd.openxmlformats-officedocument."
             "spreadsheetml.sheet")

NOMBRES_LIMPIOS = {
    "Seguimiento E2E VODAFONE.xlsx": "seguimiento.xlsx",
    "JIRA con DR.xlsx": "jira.xlsx",
    "Hoja de cálculo sin título.xlsx": "hoja.xlsx",
    "MinisterioPowerBi.csv": "ministerio.csv",
    "Seguimiento_Previsiones_Limpio_anterior.xlsx": "anterior.xlsx",
}

ARCHIVOS_CARPETA = [
    "Seguimiento E2E VODAFONE.xlsx",
    "JIRA con DR.xlsx",
    "Hoja de cálculo sin título.xlsx",
    "MinisterioPowerBi.csv",
]
REVISION = "Revision Legalizacion SEMI SemN.xlsx"

st.set_page_config(page_title="SEMI · Centro de informes",
                   page_icon=":material/analytics:", layout="wide")

st.html("""
<style>
  .block-container {padding-top: 2rem; padding-bottom: 3rem; max-width: 1400px;}
  .semi-hero {
    background: linear-gradient(120deg, #0f2b46 0%, #0f766e 100%);
    border-radius: 18px; padding: 26px 30px; color: white;
    box-shadow: 0 10px 28px rgba(15, 43, 70, .18); margin-bottom: 18px;
  }
  .semi-hero h1 {font-size: 2rem; margin: 0 0 6px 0; letter-spacing: -.02em;}
  .semi-hero p {margin: 0; opacity: .9; font-size: 1rem;}
  .semi-chip {
    display: inline-block; background: rgba(255,255,255,.14);
    border: 1px solid rgba(255,255,255,.22); border-radius: 999px;
    padding: 3px 10px; font-size: .78rem; margin-right: 6px;
  }
  div[data-testid="stMetric"] {
    background: #ffffff; border: 1px solid #e5e7eb; border-radius: 14px;
    padding: 12px 14px; box-shadow: 0 3px 10px rgba(15,23,42,.04);
  }
  .semi-note {color: #64748b; font-size: .86rem;}
</style>
<div class="semi-hero">
  <h1>SEMI · Centro de informes</h1>
  <p>Pipeline, auditoría y entregables en un solo lugar.</p>
  <span class="semi-chip">Fases 1–9</span>
  <span class="semi-chip">Windows / Mac</span>
  <span class="semi-chip">Trazabilidad</span>
</div>
""")
st.caption("Selecciona una carpeta local o sube los archivos base. "
           "La ejecución completa lanza Pipeline + Fases 6, 7, 8 y 9.")


# ----------------------------------------------------------------------
# Utilidades
# ----------------------------------------------------------------------
def entorno_hijos() -> dict:
    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONUTF8"] = "1"
    env["PYTHONUNBUFFERED"] = "1"
    vendor = Path("/tmp/my_py")
    if vendor.is_dir():
        actual = env.get("PYTHONPATH", "")
        if str(vendor) not in actual.split(os.pathsep):
            env["PYTHONPATH"] = str(vendor) + (os.pathsep + actual if actual else "")
    return env


def _guardar_subida(archivo, nombre: str):
    if archivo is None:
        return None
    SUBIDAS.mkdir(parents=True, exist_ok=True)
    destino = SUBIDAS / nombre
    destino.write_bytes(archivo.getbuffer())
    return destino


def limpiar_subidas() -> None:
    if not SUBIDAS.is_dir():
        return
    for p in SUBIDAS.iterdir():
        try:
            if p.is_dir():
                shutil.rmtree(p, ignore_errors=True)
            else:
                p.unlink()
        except OSError:
            pass


def ejecutar_con_progreso(cmd: list, timeout: int = 3600,
                          auditoria: bool = False) -> str:
    """Lanza main.py y muestra progreso, cronómetro y consola en vivo."""
    proceso = subprocess.Popen(
        cmd, cwd=str(BASE), env=entorno_hijos(),
        stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
        text=True, bufsize=1,
    )
    cola: queue.Queue = queue.Queue()

    def lector():
        try:
            for linea in iter(proceso.stdout.readline, ""):
                cola.put(linea)
        except (ValueError, OSError):
            pass
        finally:
            cola.put(None)

    threading.Thread(target=lector, daemon=True).start()

    inicio_dt = datetime.now()
    inicio = time.time()
    lineas = []
    avance = 0.0
    tope = 5.0
    ultimo = 0.0

    def refrescar(barra, reloj, consola, texto):
        trans = time.time() - inicio
        reloj.markdown(
            f"**Inicio:** {inicio_dt:%d/%m/%Y %H:%M:%S}  ·  "
            f"**Transcurrido:** {int(trans // 60):02d}:{int(trans % 60):02d}"
        )
        if lineas:
            consola.code("\n".join(lineas[-14:]), language="text")
        barra.progress(min(int(avance), 99), text=texto[:120])

    try:
        titulo = "Procesando auditoría..." if auditoria else "Procesando datos..."
        with st.status(titulo, expanded=True) as estado:
            barra = st.progress(0, text="Iniciando el pipeline...")
            reloj = st.empty()
            consola = st.empty()
            refrescar(barra, reloj, consola, "Iniciando...")

            while True:
                try:
                    linea = cola.get(timeout=0.5)
                except queue.Empty:
                    if time.time() - inicio > timeout:
                        proceso.kill()
                        raise TimeoutError(
                            f"El proceso superó {timeout // 60} minutos."
                        )
                    if time.time() - ultimo > 0.5:
                        refrescar(barra, reloj, consola,
                                  lineas[-1] if lineas else "Esperando salida...")
                        ultimo = time.time()
                    continue

                if linea is None:
                    break

                linea = linea.rstrip()
                if not linea:
                    continue
                lineas.append(linea)

                if auditoria:
                    if "[OK]" in linea:
                        avance, tope = 100, 100
                    else:
                        avance = min(95, avance + 1.5)
                elif "FASE 1" in linea:
                    avance, tope = 5, 35
                elif "FASE 2" in linea:
                    avance, tope = max(avance, 35), 60
                elif "FASE 5" in linea:
                    avance, tope = max(avance, 60), 95
                elif "[OK] Proceso completado" in linea:
                    avance, tope = 100, 100
                else:
                    avance = min(tope, avance + 0.2)

                if time.time() - ultimo > 0.35:
                    refrescar(barra, reloj, consola, linea)
                    estado.update(label=f"Procesando... {linea[:90]}")
                    ultimo = time.time()

            codigo = proceso.wait()
            if codigo != 0:
                raise RuntimeError(f"El pipeline terminó con código {codigo}.")
            avance = 100
            refrescar(barra, reloj, consola, "Proceso completado")
            estado.update(label="Proceso completado", state="complete")
    except Exception:
        if proceso.poll() is None:
            proceso.kill()
        raise
    finally:
        try:
            proceso.stdout.close()
        except Exception:
            pass
    return "\n".join(lineas)


def _iniciar_job(cmd, tipo, carpeta, extra=None):
    proc = subprocess.Popen(
        cmd, cwd=str(BASE), env=entorno_hijos(),
        stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
        text=True, bufsize=1,
    )
    cola = queue.Queue()

    def lector():
        try:
            for linea in iter(proc.stdout.readline, ""):
                cola.put(linea)
        except (ValueError, OSError):
            pass
        finally:
            cola.put(None)

    threading.Thread(target=lector, daemon=True).start()
    st.session_state.job = {
        "proc": proc, "cola": cola, "lineas": [], "inicio": time.time(),
        "inicio_dt": datetime.now(), "tipo": tipo, "carpeta": str(carpeta),
        "extra": extra or {}, "fin": False, "error": None, "avance": 0,
    }
    st.rerun()


@st.fragment(run_every=1.0)
def _render_job():
    job = st.session_state.get("job")
    if not job:
        return
    proc, cola = job["proc"], job["cola"]
    while True:
        try:
            linea = cola.get_nowait()
        except queue.Empty:
            break
        if linea is None:
            job["fin"] = True
            break
        linea = linea.rstrip()
        if linea:
            job["lineas"].append(linea)

    lineas = job["lineas"]
    if job["tipo"] == "pipeline":
        if any("FASE 5" in l for l in lineas):
            job["avance"] = max(job["avance"], 60)
        elif any("FASE 2" in l for l in lineas):
            job["avance"] = max(job["avance"], 35)
        elif any("FASE 1" in l for l in lineas):
            job["avance"] = max(job["avance"], 5)
        if any("[OK] Proceso completado" in l for l in lineas):
            job["avance"] = 99
    else:
        job["avance"] = min(95, job["avance"] + 2)

    trans = time.time() - job["inicio"]
    st.subheader("⏳ " + (
        "Pipeline (Fases 1, 2 y 5)" if job["tipo"] == "pipeline"
        else "Auditoría de tickets" if job["tipo"] == "auditoria"
        else "Comprobando integridad de los archivos" if job["tipo"] == "sanity"
        else "Fichero (Fase 7)" if job["tipo"] == "fase7"
        else "Adicionales (Fase 8)" if job["tipo"] == "fase8"
        else "GAP SEMI (Fase 9)" if job["tipo"] == "fase9"
        else "Ejecución completa (Fases 1–9)" if job["tipo"] == "todo"
        else f"Fase {job['tipo'][-1]}" if job["tipo"].startswith("fase")
        else job["tipo"]))
    st.markdown(
        f"**Inicio:** {job['inicio_dt']:%d/%m/%Y %H:%M:%S}  ·  "
        f"**Transcurrido:** {int(trans // 60):02d}:{int(trans % 60):02d}"
    )
    st.progress(min(job["avance"], 99), text=lineas[-1][:120] if lineas else "Iniciando...")
    if lineas:
        st.code("\n".join(lineas[-14:]), language="text")

    if st.button("🛑 Detener Proceso", type="secondary", width="stretch"):
        try:
            proc.kill()
        except Exception:
            pass
        st.session_state.job = None
        st.session_state.job_error = "Proceso detenido por el usuario."
        st.rerun(scope="app")

    if proc.poll() is not None and (job["fin"] or cola.empty()):
        if proc.returncode not in (0, None):
            st.session_state.job_error = (
                "El proceso terminó con errores (código "
                f"{proc.returncode}). Revisa la consola."
            )
        logtxt = "\n".join(lineas)
        nombre_log = {"pipeline": "Pipeline", "auditoria": "Auditoría",
                      "fase7": "Fase 7", "fase8": "Fase 8",
                      "fase9": "Fase 9", "todo": "Ejecución completa",
                      "fase1": "Fase 1", "fase2": "Fase 2", "fase5": "Fase 5",
                      "sanity": "Sanity"}.get(
                          job["tipo"], job["tipo"])
        etiqueta = f"{nombre_log} · {job['inicio_dt']:%d/%m %H:%M}"
        st.session_state.setdefault("logs", {})[etiqueta] = logtxt
        if job["tipo"] == "sanity":
            try:
                datos_s = json.loads(Path(job["extra"]["sanity_out"]).read_text())
            except Exception as e:  # noqa: BLE001
                st.session_state.job_error = f"No se pudo leer el sanity check: {e}"
            else:
                if datos_s.get("bajada"):
                    st.session_state.sanity_pending = {
                        "anterior": datos_s["anterior"],
                        "actual": datos_s["actual"],
                        "cmd": job["extra"]["pipeline_cmd"],
                        "carpeta": job["carpeta"],
                        "extra": job["extra"]["pipeline_extra"],
                    }
                else:
                    _iniciar_job(job["extra"]["pipeline_cmd"], "pipeline",
                                 Path(job["carpeta"]),
                                 job["extra"]["pipeline_extra"])
        elif job["tipo"] == "pipeline":
            carpeta = Path(job["carpeta"])
            try:
                datos = leer_salidas(carpeta)
                datos.update({"elapsed": trans, "log": "\n".join(lineas),
                              "carpeta": str(carpeta),
                              "datos": job["extra"].get("datos"),
                              "jira": job["extra"].get("jira"),
                              "hoja": job["extra"].get("hoja")})
                st.session_state.resultado = datos
                if job["extra"].get("limpiar"):
                    limpiar_subidas()
            except Exception as e:  # noqa: BLE001
                st.session_state.job_error = str(e)
        elif job["tipo"] == "todo":
            st.session_state.todo_msg = "Ejecución completa terminada."
        elif job["tipo"] in ("fase1", "fase2", "fase5"):
            st.session_state.fase_msg = (
                f"{job['tipo'].replace('fase', 'Fase ')} completada.")
        elif job["tipo"] == "fase9":
            f = Path(job["extra"]["gap"])
            if f.is_file():
                st.session_state.f9_result = (f.name, f.read_bytes())
            else:
                st.session_state.job_error = "No se generó el GAP SEMI."
        elif job["tipo"] == "fase8":
            f = Path(job["extra"]["ad"])
            if f.is_file():
                st.session_state.f8_result = (f.name, f.read_bytes())
            else:
                st.session_state.job_error = "No se generó el Adicionales."
        elif job["tipo"] == "auditoria":
            f = Path(job["carpeta"]) / "Auditoria_Tickets_Faltantes.xlsx"
            if f.is_file():
                st.session_state.audit_result = (f.name, f.read_bytes())
            else:
                st.session_state.job_error = "No se generó la auditoría."
        else:
            f = Path(job["extra"]["out"])
            if f.is_file():
                st.session_state.f7_result = (f.name, f.read_bytes())
            else:
                st.session_state.job_error = "No se generó el FICHERO."
        st.session_state.job = None
        st.rerun(scope="app")



PATRONES_PREV = ("*Previsiones_Limpio*.xlsx",
                 "*PREVISIONES*LIMPIO*.xlsx",
                 "*Previsiones*Limpio*.xlsx")


def _buscar_prev():
    """Carpeta con un Seguimiento_Previsiones_Limpio, aunque esté renombrado."""
    candidatas = []
    actual = st.session_state.get("resultado")
    if actual:
        candidatas.append(Path(actual["carpeta"]))
    if modo_ruta:
        candidatas += [ruta / "resultados_app", ruta, ruta / "resultados"]
    candidatas += [SUBIDAS / "resultados_app",
                   BASE / "Nueva carpeta (2)" / "resultados_app",
                   BASE / "Nueva carpeta (2)" / "resultados",
                   BASE / "Nueva carpeta (2)"]
    vistos = set()
    for c in candidatas:
        if not c or str(c) in vistos:
            continue
        vistos.add(str(c))
        if (c / "Seguimiento_Previsiones_Limpio.xlsx").is_file():
            return c
        for patron in PATRONES_PREV:
            if list(c.glob(patron)):
                return c
    return None


def _prev_file(base=None):
    """Ruta exacta del PREVISIONES anterior, admitiendo nombres alternativos."""
    if base and Path(base).is_file():
        return Path(base)
    carpeta = Path(base) if base else _buscar_prev()
    if not carpeta or not carpeta.is_dir():
        return None
    fijo = carpeta / "Seguimiento_Previsiones_Limpio.xlsx"
    if fijo.is_file():
        return fijo
    for patron in PATRONES_PREV:
        encontrados = sorted(carpeta.glob(patron),
                             key=lambda p: p.stat().st_mtime, reverse=True)
        if encontrados:
            return encontrados[0]
    return None


def _contar_col(path, hoja, col, filas_cabecera=1):
    if not path or not Path(path).is_file():
        return None
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        if hoja not in wb.sheetnames:
            wb.close()
            return None
        ws = wb[hoja]
        n = sum(1 for f in ws.iter_rows(min_row=filas_cabecera + 1,
                                        min_col=col, max_col=col,
                                        values_only=True)
                if f[0] not in (None, ""))
        wb.close()
        return n
    except Exception:
        return None


def _sanity_tickets(jira, hoja):
    """Devuelve (anterior, actual) si el recuento ha bajado."""
    base = _buscar_prev()
    if base is None:
        return None
    prev_file = _prev_file(base)
    anterior = _contar_col(prev_file, "DATA IN", 1, filas_cabecera=2)
    j = _contar_col(jira, "Hoja 1", 2)
    h = _contar_col(hoja, "Hoja 2", 1)
    actual = max([x for x in (j, h) if x is not None], default=None)
    if anterior and actual is not None and actual < anterior:
        return anterior, actual
    return None

def leer_salidas(carpeta: Path) -> dict:
    legales = sorted(carpeta.glob("*_legal ministerio.xlsx"),
                     key=lambda p: p.stat().st_mtime)
    archivos = {
        "seg": carpeta / "seguimiento.xlsx",
        "prev": carpeta / "Seguimiento_Previsiones_Limpio.xlsx",
    }
    faltan = [p.name for p in archivos.values() if not p.is_file()]
    if not legales:
        faltan.append("*_legal ministerio.xlsx")
    if faltan:
        raise RuntimeError("No se generaron: " + ", ".join(faltan))
    datos = {k: p.read_bytes() for k, p in archivos.items()}
    datos["legal"] = legales[-1].read_bytes()
    datos["legal_name"] = legales[-1].name
    return datos


# ----------------------------------------------------------------------
# 1 · Origen de los datos
# ----------------------------------------------------------------------
if st.session_state.get("job"):
    _render_job()
    st.stop()

_err = st.session_state.pop("job_error", None)
if _err:
    st.warning(_err)

_pend = st.session_state.get("sanity_pending")
if _pend:
    st.warning(
        f"Atención: el número de tickets ha bajado de {_pend['anterior']:,} "
        f"a {_pend['actual']:,}. ¿Seguro que los archivos de Jira son correctos?"
    )
    c1, c2 = st.columns(2)
    with c1:
        if st.button("✅ Sí, continuar", type="primary", width="stretch"):
            st.session_state.pop("sanity_pending", None)
            _iniciar_job(_pend["cmd"], "pipeline", Path(_pend["carpeta"]),
                         _pend["extra"])
    with c2:
        if st.button("❌ Cancelar", width="stretch"):
            st.session_state.pop("sanity_pending", None)
            st.rerun()
    st.stop()

st.subheader("1 · Origen de los datos")
ruta_texto = st.text_input(
    "Ruta local de la carpeta de trabajo (opcional)",
    placeholder=r"C:\Users\describa\Downloads\Nueva carpeta (2)",
    help="Si la indicas, la app usa esos archivos y no sube nada. "
         "Debe contener los 5 archivos y, preferiblemente, la Revision.",
)

ruta = Path(ruta_texto.strip()).expanduser() if ruta_texto.strip() else None
modo_ruta = ruta is not None
anterior_txt = st.text_input(
    "Archivo anterior Seguimiento_Previsiones_Limpio.xlsx (opcional)",
    placeholder=r"C:\...\Seguimiento_Previsiones_Limpio.xlsx",
    help="Puede ser cualquier nombre que contenga 'Previsiones_Limpio'. "
         "Si se deja vacío, se busca automáticamente por patrón.",
)
anterior_path = Path(anterior_txt.strip()).expanduser() if anterior_txt.strip() else None
revision_local = None
anterior_local = None
faltan_carpeta: list = []
revision_local = None

if modo_ruta:
    if not ruta.is_dir():
        st.error(f"La carpeta no existe: `{ruta}`")
        faltan_carpeta = ["(carpeta no encontrada)"]
    else:
        faltan_carpeta = [n for n in ARCHIVOS_CARPETA if not (ruta / n).is_file()]
        rev = ruta / REVISION
        revision_local = rev if rev.is_file() else None
        if anterior_path and anterior_path.is_file():
            anterior_local = anterior_path
        elif _prev_file(ruta):
            anterior_local = _prev_file(ruta)
        elif _prev_file():
            anterior_local = _prev_file()
        if anterior_local is None:
            st.warning("Sin archivo anterior: PREVISIONES se generará desde cero, "
                       "sin heredar fórmulas.")
        if faltan_carpeta:
            st.error("Faltan en la carpeta: " + ", ".join(faltan_carpeta))
        else:
            st.success(f"Archivos base encontrados en `{ruta}`")
        if revision_local is None:
            st.warning(
                f"No se encontró `{REVISION}`; se usará la de la carpeta del proyecto."
            )
else:
    st.caption("O sube los archivos aquí:")
    col1, col2 = st.columns(2)
    with col1:
        up_seg = st.file_uploader("Seguimiento E2E VODAFONE.xlsx", type=["xlsx"], key="seg")
        up_jira = st.file_uploader("JIRA con DR.xlsx", type=["xlsx"], key="jira")
        up_anterior = st.file_uploader(
            "Seguimiento_Previsiones_Limpio.xlsx (semana anterior, opcional)",
            type=["xlsx"], key="anterior")
    with col2:
        up_hoja = st.file_uploader("Hoja de cálculo sin título.xlsx", type=["xlsx"],
                                   key="hoja")
        up_csv = st.file_uploader("MinisterioPowerBi.csv", type=["csv"], key="csv")

    subidos = {
        "Seguimiento E2E VODAFONE.xlsx": up_seg,
        "JIRA con DR.xlsx": up_jira,
        "Hoja de cálculo sin título.xlsx": up_hoja,
        "MinisterioPowerBi.csv": up_csv,
        "Seguimiento_Previsiones_Limpio_anterior.xlsx": up_anterior,
    }
    faltan_subida = [n for n, f in subidos.items()
                     if f is None and "anterior" not in n]
    if faltan_subida:
        st.info("Faltan por subir: " + ", ".join(faltan_subida))
    else:
        st.success("Los 5 archivos están listos.")



st.subheader("1b · Ejecución por fase")
datos_btn = ruta if modo_ruta else BASE / "Nueva carpeta (2)"
salida_btn = datos_btn / "resultados_app"
f1, f2, f5 = st.columns(3)

with f1:
    if st.button("▶️ Ejecutar Fase 1", width="stretch"):
        cmd = [
            sys.executable, str(HERE / "fase1_seguimiento.py"),
            f"--seguimiento={datos_btn / 'Seguimiento E2E VODAFONE.xlsx'}",
            f"--jira={datos_btn / 'JIRA con DR.xlsx'}",
            f"--hoja={datos_btn / 'Hoja de cálculo sin título.xlsx'}",
            f"--datos={datos_btn}",
            f"--jira-out={salida_btn / 'JIRA.xlsx'}",
            f"--out={salida_btn}", "--refresh",
        ]
        _iniciar_job(cmd, "fase1", salida_btn,
                     {"datos": str(datos_btn), "jira": str(datos_btn / "JIRA con DR.xlsx"),
                      "hoja": str(datos_btn / "Hoja de cálculo sin título.xlsx")})

with f2:
    if st.button("▶️ Ejecutar Fase 2", width="stretch"):
        cmd = [
            sys.executable, str(HERE / "fase2_legal.py"),
            f"--csv={datos_btn / 'MinisterioPowerBi.csv'}",
            f"--out={salida_btn}",
        ]
        _iniciar_job(cmd, "fase2", salida_btn)

with f5:
    if st.button("▶️ Ejecutar Fase 5", width="stretch"):
        prev = _buscar_prev()
        prev_file = _prev_file(prev or salida_btn)
        legal = sorted(salida_btn.glob("*_legal ministerio.xlsx"),
                       key=lambda p: p.stat().st_mtime)
        cmd = [
            sys.executable, str(HERE / "fase5_previsiones.py"),
            f"--anterior={prev_file if prev_file else salida_btn / 'Seguimiento_Previsiones_Limpio.xlsx'}",
            f"--jira={(salida_btn / 'JIRA.xlsx') if (salida_btn / 'JIRA.xlsx').is_file() else datos_btn / 'JIRA.xlsx'}",
            f"--legal={legal[-1] if legal else salida_btn / (f'{date.today():%d%m%Y}_legal ministerio.xlsx')}",
            f"--seguimiento={salida_btn / 'seguimiento.xlsx'}",
            f"--hoja={datos_btn / 'Hoja de cálculo sin título.xlsx'}",
            f"--revision={datos_btn / 'Revision Legalizacion SEMI SemN.xlsx'}",
            f"--out={salida_btn / 'Seguimiento_Previsiones_Limpio.xlsx'}",
        ]
        _iniciar_job(cmd, "fase5", salida_btn)

if st.session_state.get("fase_msg"):
    st.success(st.session_state.pop("fase_msg"))


st.subheader("1c · Ejecución completa")
if modo_ruta:
    if st.button("🚀 Ejecutar Todo (Pipeline + Fases 6, 7, 8 y 9)",
                 type="primary", width="stretch",
                 help="Lanza el pipeline completo y, al terminar, auditoría, "
                      "FICHERO, Adicionales y GAP SEMI."):
        prev = _prev_file(ruta)
        cmd = [sys.executable, str(HERE / "main_todo.py"),
               f"--datos={ruta}", f"--out={salida_btn}"]
        if prev:
            cmd.append(f"--anterior={prev}")
        _iniciar_job(cmd, "todo", salida_btn)
else:
    st.info("La ejecución completa requiere indicar una carpeta local.")
if st.session_state.get("todo_msg"):
    st.success(st.session_state.pop("todo_msg"))


pangolin_user = _pangolin_user()
with st.sidebar:
    st.subheader("Asistente SEMI")
    if not disponible():
        st.caption("Configura `FREELLM_BASE_URL` (y opcionalmente "
                   "`FREELLM_API_KEY` y `FREELLM_MODEL`) para activar el asistente.")
    elif not pangolin_user:
        st.warning("Inicia sesión para usar el asistente.")
        st.link_button("🔐 Iniciar sesión con Pangolin", _pangolin_login_url(),
                       width="stretch")
        st.caption("La app sigue funcionando; solo el asistente está desactivado.")
    else:
        st.success(f"Autenticado: {pangolin_user}")
        st.caption("El chat está disponible en la página principal.")
    st.divider()
    st.caption("v1.0 · SEMI")

if disponible() and pangolin_user:
    st.subheader("Asistente SEMI")
    if "ai_msgs" not in st.session_state:
        st.session_state.ai_msgs = []
    for rol, texto in st.session_state.ai_msgs[-6:]:
        st.markdown(f"**{'Tú' if rol == 'user' else 'Asistente'}:** {texto}")
    pregunta = st.chat_input("Pregunta sobre los informes")
    if pregunta:
        res = st.session_state.get("resultado") or {}
        contexto = (f"Resultado del pipeline: {res.get('carpeta', 'sin datos')}. "
                    "Fases: ZOOM con 7 escenarios, PREVISIONES, Adicionales, GAP SEMI.")
        st.session_state.ai_msgs.append(("user", pregunta.strip()))
        with st.spinner("Consultando FreeLLMApi..."):
            respuesta = preguntar(pregunta.strip(), contexto)
        st.session_state.ai_msgs.append(("assistant", respuesta))
        st.rerun()

# ----------------------------------------------------------------------
# 2 · Ejecución
# ----------------------------------------------------------------------
if "resultado" not in st.session_state:
    st.session_state.resultado = None

st.subheader("2 · Ejecución")
pulsado = st.button("🚀 Ejecutar Proceso", type="primary", width="stretch")

if pulsado:
    st.session_state.resultado = None
    error = None
    carpeta_salida = None
    limpiar = False

    try:
        if modo_ruta:
            if faltan_carpeta:
                raise RuntimeError("Revisa la carpeta: " + ", ".join(faltan_carpeta))
            carpeta_salida = ruta / "resultados_app"
            carpeta_salida.mkdir(parents=True, exist_ok=True)
            cmd = [
                sys.executable, str(MAIN),
                f"--seguimiento={ruta / 'Seguimiento E2E VODAFONE.xlsx'}",
                f"--jira={ruta / 'JIRA con DR.xlsx'}",
                f"--hoja={ruta / 'Hoja de cálculo sin título.xlsx'}",
                f"--csv={ruta / 'MinisterioPowerBi.csv'}",
                f"--datos={ruta}",
                f"--jira-out={carpeta_salida / 'JIRA.xlsx'}",
                f"--out={carpeta_salida}",
            ]
            jira_path = ruta / "JIRA con DR.xlsx"
            hoja_path = ruta / "Hoja de cálculo sin título.xlsx"
            datos_path = ruta
            if anterior_local is not None:
                cmd.append(f"--anterior={anterior_local}")
            if revision_local is not None:
                cmd.append(f"--revision={revision_local}")
        else:
            if faltan_subida:
                raise RuntimeError("Faltan archivos por subir: "
                                   + ", ".join(faltan_subida))
            SUBIDAS.mkdir(parents=True, exist_ok=True)
            SALIDA.mkdir(parents=True, exist_ok=True)
            limpiar = True
            rutas = {}
            for etiqueta, archivo in subidos.items():
                if archivo is None:
                    continue
                destino = SUBIDAS / NOMBRES_LIMPIOS[etiqueta]
                destino.write_bytes(archivo.getvalue())
                rutas[etiqueta] = destino
            carpeta_salida = SALIDA
            cmd = [
                sys.executable, str(MAIN),
                f"--seguimiento={rutas['Seguimiento E2E VODAFONE.xlsx']}",
                f"--jira={rutas['JIRA con DR.xlsx']}",
                f"--hoja={rutas['Hoja de cálculo sin título.xlsx']}",
                f"--csv={rutas['MinisterioPowerBi.csv']}",
                f"--jira-out={SALIDA / 'JIRA.xlsx'}",
                f"--out={SALIDA}",
            ]
            jira_path = rutas["JIRA con DR.xlsx"]
            hoja_path = rutas["Hoja de cálculo sin título.xlsx"]
            datos_path = BASE / "Nueva carpeta (2)"
            if up_anterior is not None:
                cmd.append(f"--anterior={rutas['Seguimiento_Previsiones_Limpio_anterior.xlsx']}")

        extra = {"datos": str(datos_path), "jira": str(jira_path),
                 "hoja": str(hoja_path), "limpiar": limpiar}
        prev = _buscar_prev()
        sanity_out = SUBIDAS / "sanity.json"
        cmd_sanity = [
            sys.executable, str(HERE / "sanity_tickets.py"),
            f"--jira={jira_path}", f"--hoja={hoja_path}",
            f"--prev={prev / 'Seguimiento_Previsiones_Limpio.xlsx' if prev else ''}",
            f"--out={sanity_out}",
        ]
        _iniciar_job(cmd_sanity, "sanity", carpeta_salida, {
            "pipeline_cmd": cmd, "pipeline_extra": extra,
            "sanity_out": str(sanity_out),
        })

    except TimeoutError as e:
        error = str(e)
    except Exception as e:  # noqa: BLE001
        error = str(e)
    finally:
        if limpiar:
            limpiar_subidas()

    if error:
        st.error(error)
        st.caption("Revisa el registro o ejecuta `main.py` en terminal para ver el detalle.")


# ----------------------------------------------------------------------
# 3 · Resultados
# ----------------------------------------------------------------------
res = st.session_state.resultado
if res:
    st.subheader("3 · Resultados")
    st.success(f"✅ Proceso completado en {res['elapsed']:.1f} s")

    d1, d2, d3 = st.columns(3)
    with d1:
        st.download_button(
            "⬇️ seguimiento.xlsx",
            data=res["seg"],
            file_name="seguimiento.xlsx",
            mime=MIME_XLSX,
            width="stretch",
            key="dl_seg",
        )
        st.caption(f"{len(res['seg']) / 1e6:.2f} MB · NUEVO SEGUIMIENTO")
    with d2:
        st.download_button(
            f"⬇️ {res.get('legal_name', 'legal ministerio.xlsx')}",
            data=res["legal"],
            file_name=res.get("legal_name", "legal ministerio.xlsx"),
            mime=MIME_XLSX,
            width="stretch",
            key="dl_legal",
        )
        st.caption(f"{len(res['legal']) / 1e6:.2f} MB · legal_vdf / legal_osp")
    with d3:
        st.download_button(
            "⬇️ Seguimiento_Previsiones_Limpio.xlsx",
            data=res["prev"],
            file_name="Seguimiento_Previsiones_Limpio.xlsx",
            mime=MIME_XLSX,
            width="stretch",
            key="dl_prev",
        )
        st.caption(f"{len(res['prev']) / 1e6:.2f} MB · 7 hojas")

    with st.expander("Ver registro de ejecución"):
        st.code(res["log"], language="text")

st.divider()
st.caption(
    "Fase 1: actualiza el Seguimiento E2E. Fase 2: genera el Legal VDF/OSP. "
    "Fase 5: construye el Seguimiento de Previsiones limpio (ZOOM incluido)."
)

# ----------------------------------------------------------------------
# 4 · Auditoría de tickets
# ----------------------------------------------------------------------
st.subheader("4 · Auditoría de tickets")
if st.button("🔎 Ejecutar Auditoría de Tickets", width="stretch"):
    st.session_state.audit_result = None
    base_audit = _buscar_prev()
    prev_audit = _prev_file(base_audit)
    if base_audit is None or prev_audit is None:
        st.warning("No hay una ejecución previa. Ejecuta el pipeline o indica una "
                   "carpeta con resultados_app completo.")
    else:
        datos_base = Path(res.get("datos")) if res else (
            ruta if modo_ruta else BASE / "Nueva carpeta (2)")
        jira_a = base_audit / "JIRA.xlsx"
        if not jira_a.is_file():
            jira_a = datos_base / "JIRA.xlsx"
        hoja_a = datos_base / "Hoja de cálculo sin título.xlsx"
        salida_audit = base_audit / "Auditoria_Tickets_Faltantes.xlsx"
        cmd = [
            sys.executable, str(HERE / "fase6_auditoria.py"),
            f"--jira={jira_a}", f"--hoja={hoja_a}",
            f"--seguimiento={base_audit / 'seguimiento.xlsx'}",
            f"--prev={prev_audit}",
            f"--out={salida_audit}",
        ]
        _iniciar_job(cmd, "auditoria", base_audit)

ares = st.session_state.get("audit_result")
if ares:
    st.success("Auditoría completada.")
    st.download_button(f"⬇️ {ares[0]}", data=ares[1], file_name=ares[0],
                       mime=MIME_XLSX, width="stretch", key="dl_audit")

# ----------------------------------------------------------------------
# 5 · Fichero de trabajo (Fase 7)
# ----------------------------------------------------------------------
st.subheader("5 · Fichero de trabajo (Fase 7)")
rfoa_txt = st.text_input(
    "Ruta de Previsiones de RFOA_central.xlsx (opcional)",
    placeholder=r"C:\...\Previsiones de RFOA_central.xlsx",
    help="Si se deja vacío, se busca en la carpeta de datos de la Fase 1.",
)
if st.button("📁 Generar Fichero (Fase 7)", width="stretch"):
    st.session_state.f7_result = None
    base_f7 = _buscar_prev()
    prev_f7 = _prev_file(base_f7)
    if base_f7 is None or prev_f7 is None:
        st.warning("No hay una ejecución previa. Ejecuta el pipeline o indica una "
                   "carpeta con resultados_app completo.")
    else:
        datos_f7 = Path(res.get("datos")) if res else (
            ruta if modo_ruta else BASE / "Nueva carpeta (2)")
        rfoa = (Path(rfoa_txt.strip()).expanduser() if rfoa_txt.strip()
                else datos_f7 / "Previsiones de RFOA_central.xlsx")
        salida_f7 = base_f7 / f"{date.today():%d%m%Y}_FICHERO.xlsx"
        cmd = [
            sys.executable, str(HERE / "fase7_fichero.py"),
            f"--prev={prev_f7}",
            f"--rfoa={rfoa}",
            f"--out={salida_f7}",
        ]
        _iniciar_job(cmd, "fase7", base_f7, {"out": str(salida_f7)})

f7res = st.session_state.get("f7_result")
if f7res:
    st.success("Fichero generado.")
    st.download_button(f"⬇️ {f7res[0]}", data=f7res[1], file_name=f7res[0],
                       mime=MIME_XLSX, width="stretch", key="dl_f7")

# ----------------------------------------------------------------------
# 6 · Adicionales (Fase 8)
# ----------------------------------------------------------------------
st.subheader("6 · Adicionales (Fase 8)")
ad_txt = st.text_input(
    "Ruta de ADICIONALES SEGUIMIENTO.xlsx (opcional)",
    placeholder=r"C:\...\ADICIONALES SEGUIMIENTO.xlsx")
jira8_txt = st.text_input(
    "Ruta de JIRA.xlsx para Fase 8 (opcional)",
    placeholder=r"C:\...\JIRA.xlsx")
with st.expander("Explorar archivos para Fase 8"):
    up_ad8 = st.file_uploader("ADICIONALES SEGUIMIENTO.xlsx", type=["xlsx"],
                              key="up_ad8")
    up_jira8 = st.file_uploader("JIRA.xlsx", type=["xlsx"], key="up_jira8")
if st.button("📝 Actualizar Adicionales (Fase 8)", width="stretch"):
    st.session_state.f8_result = None
    datos_f8 = ruta if modo_ruta else BASE / "Nueva carpeta (2)"
    ad = Path(ad_txt.strip()).expanduser() if ad_txt.strip() else (
        datos_f8 / "ADICIONALES SEGUIMIENTO.xlsx")
    datos_f8 = ad.parent
    if jira8_txt.strip():
        jira_f8 = Path(jira8_txt.strip()).expanduser()
    elif (datos_f8 / "resultados_app" / "JIRA.xlsx").is_file():
        jira_f8 = datos_f8 / "resultados_app" / "JIRA.xlsx"
    else:
        jira_f8 = datos_f8 / "JIRA.xlsx"
    backup = datos_f8 / "ADICIONALES SEGUIMIENTO_WN-1.xlsx"
    salida_f8 = datos_f8 / "resultados_app" / "ADICIONALES_SEMI_Limpio.xlsx"
    if not ad.is_file() or not jira_f8.is_file():
        st.warning("Faltan ADICIONALES SEGUIMIENTO.xlsx o JIRA.xlsx en la "
                   "carpeta de datos.")
    else:
        cmd = [
            sys.executable, str(HERE / "fase8_adicionales.py"),
            f"--adicionales={ad}", f"--jira={jira_f8}", f"--backup={backup}",
            f"--out={salida_f8}",
        ]
        _iniciar_job(cmd, "fase8", datos_f8, {"ad": str(salida_f8)})

f8res = st.session_state.get("f8_result")
if f8res:
    st.success("Adicionales actualizado.")
    st.download_button(f"⬇️ {f8res[0]}", data=f8res[1], file_name=f8res[0],
                       mime=MIME_XLSX, width="stretch", key="dl_f8")


# ----------------------------------------------------------------------
# 7 · GAP SEMI (Fase 9)
# ----------------------------------------------------------------------
st.subheader("7 · GAP SEMI (Fase 9)")
jira9_txt = st.text_input(
    "Ruta de JIRA.xlsx para Fase 9 (opcional)",
    placeholder=r"C:\...\JIRA.xlsx")
seg9_txt = st.text_input(
    "Ruta de seguimiento.xlsx para Fase 9 (opcional)",
    placeholder=r"C:\...\seguimiento.xlsx")
with st.expander("Explorar archivos para Fase 9"):
    up_jira9 = st.file_uploader("JIRA.xlsx", type=["xlsx"], key="up_jira9")
    up_seg9 = st.file_uploader("seguimiento.xlsx", type=["xlsx"], key="up_seg9")
if st.button("📈 Actualizar GAP SEMI (Fase 9)", width="stretch"):
    st.session_state.f9_result = None
    datos_f9 = ruta if modo_ruta else BASE / "Nueva carpeta (2)"
    app9 = datos_f9 / "resultados_app"
    jira9 = _guardar_subida(up_jira9, "JIRA_fase9.xlsx") or (
        Path(jira9_txt.strip()).expanduser() if jira9_txt.strip()
        else (app9 / "JIRA.xlsx" if (app9 / "JIRA.xlsx").is_file()
              else datos_f9 / "JIRA.xlsx"))
    datos_f9 = jira9.parent
    app9 = datos_f9 / "resultados_app"
    seg9 = _guardar_subida(up_seg9, "seguimiento_fase9.xlsx") or (
        Path(seg9_txt.strip()).expanduser() if seg9_txt.strip()
        else (app9 / "seguimiento.xlsx" if (app9 / "seguimiento.xlsx").is_file()
              else datos_f9 / "resultados" / "seguimiento.xlsx"))
    salida_gap = app9 / "GAP_SEMI_Limpio.xlsx"
    if not jira9.is_file() or not seg9.is_file():
        st.warning("Faltan JIRA.xlsx o seguimiento.xlsx para la Fase 9.")
    else:
        cmd = [
            sys.executable, str(HERE / "fase9_gapsemi.py"),
            f"--jira={jira9}", f"--seguimiento={seg9}", f"--out={salida_gap}",
        ]
        _iniciar_job(cmd, "fase9", app9, {"gap": str(salida_gap)})

f9res = st.session_state.get("f9_result")
if f9res:
    st.success("GAP SEMI generado.")
    st.download_button(f"⬇️ {f9res[0]}", data=f9res[1], file_name=f9res[0],
                       mime=MIME_XLSX, width="stretch", key="dl_f9")


# ----------------------------------------------------------------------
# Registro persistente
# ----------------------------------------------------------------------
logs = st.session_state.get("logs", {})
if logs:
    with st.expander("Registro de ejecución (persistente)", expanded=False):
        tabs = st.tabs(list(logs.keys()))
        for tab, (nombre, texto) in zip(tabs, logs.items()):
            with tab:
                st.code(texto, language="text")
