"""
scheduling.py — Gestión de programación de tests automáticos.
Carga, guarda y limpia el archivo json/programacion_test.json que define
qué países, en qué horarios y con qué browser se ejecutan automáticamente.
"""
import os
import json
import tempfile
from contextlib import contextmanager
from datetime import date, datetime

# === RUTAS BASE ===
# Se importan de osocio/paths.py, que es el unico lugar que resuelve la raiz
# (y el unico que contempla el caso empaquetado con PyInstaller).
from osocio.paths import JSON_DIR  # noqa: E402


_DIAS_ES = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]


@contextmanager
def _lock_archivo(ruta):
    """Bloquea el estado del scheduler entre procesos en Windows y POSIX."""
    with open(ruta, "a+b") as archivo:
        if os.name == "nt":
            import msvcrt

            archivo.seek(0, os.SEEK_END)
            if archivo.tell() == 0:
                archivo.write(b"\0")
                archivo.flush()
            archivo.seek(0)
            msvcrt.locking(archivo.fileno(), msvcrt.LK_LOCK, 1)
            try:
                yield
            finally:
                archivo.seek(0)
                msvcrt.locking(archivo.fileno(), msvcrt.LK_UNLCK, 1)
        else:
            import fcntl

            fcntl.flock(archivo.fileno(), fcntl.LOCK_EX)
            try:
                yield
            finally:
                fcntl.flock(archivo.fileno(), fcntl.LOCK_UN)


def reclamar_slot_programado(modo, dia, hora, fecha=None, filename="scheduler_triggered.json"):
    """Reclama una sola vez un horario diario, compartido por ambos schedulers."""
    if modo not in ("leads", "masivo"):
        raise ValueError(f"Modo de programación inválido: {modo}")
    if dia not in _DIAS_ES:
        raise ValueError(f"Día de programación inválido: {dia}")
    if len(hora) != 5 or hora[2] != ":":
        raise ValueError(f"Horario de programación inválido: {hora}")

    fecha = fecha or date.today()
    fecha_iso = fecha.isoformat() if isinstance(fecha, date) else str(fecha)
    os.makedirs(JSON_DIR, exist_ok=True)
    estado_path = os.path.join(JSON_DIR, filename)
    lock_path = os.path.join(JSON_DIR, ".scheduler_triggered.lock")
    key = "|".join((modo, dia, hora))

    with _lock_archivo(lock_path):
        try:
            with open(estado_path, encoding="utf-8") as archivo:
                estado = json.load(archivo)
        except FileNotFoundError:
            estado = {}
        if not isinstance(estado, dict):
            raise ValueError(f"Estado del scheduler inválido: {estado_path}")
        if estado.get(key) == fecha_iso:
            return False

        estado[key] = fecha_iso
        temporal = None
        try:
            with tempfile.NamedTemporaryFile(
                "w",
                encoding="utf-8",
                dir=JSON_DIR,
                prefix=".scheduler_triggered_",
                suffix=".tmp",
                delete=False,
            ) as archivo:
                temporal = archivo.name
                json.dump(estado, archivo, ensure_ascii=False)
                archivo.flush()
                os.fsync(archivo.fileno())
            os.replace(temporal, estado_path)
            temporal = None
        finally:
            if temporal and os.path.exists(temporal):
                os.remove(temporal)
        return True


def reclamar_slot_actual(programacion, modo="leads", hora_programada=None, ahora=None):
    """Reclama el slot actual o el horario explícito de una tarea de Windows.

    Retorna (reclamado, hora) si hay un slot aplicable; None si la invocación no
    corresponde a una ventana programada.
    """
    if not programacion:
        return None
    ahora = ahora or datetime.now()
    dia = _DIAS_ES[ahora.weekday()]
    hora = hora_programada
    if hora is None:
        minuto_actual = ahora.hour * 60 + ahora.minute
        for candidata in (programacion.get("horarios") or {}).get(dia, []):
            try:
                hh, mm = int(candidata[:2]), int(candidata[3:5])
            except (TypeError, ValueError):
                continue
            inicio = hh * 60 + mm
            if inicio <= minuto_actual < inicio + 15:
                hora = candidata
                break
    if hora is None:
        return None
    return reclamar_slot_programado(modo, dia, hora, ahora.date()), hora


def guardar_programacion(programacion, filename="programacion_test.json"):
    """Guarda la programación en archivo JSON. None = eliminar. Soporta esquema semanal y legado."""
    try:
        if programacion is None:
            json_path = os.path.join(JSON_DIR, filename)
            if os.path.exists(json_path):
                os.remove(json_path)
                print(f"Archivo {filename} eliminado")
            return True

        if not os.path.exists(JSON_DIR):
            os.makedirs(JSON_DIR)

        if programacion.get("tipo") == "semanal":
            # Se parte de la programación completa para no perder los campos propios
            # de cada modo (revisión masiva, t3_also, columnas del Excel matriz…) y
            # después se normalizan los campos base con sus valores por defecto.
            serializable = {k: v for k, v in programacion.items() if k != "fecha_hora"}
            serializable.update({
                "tipo": "semanal",
                "modo_tarea": programacion.get("modo_tarea", "leads"),
                "horarios":    programacion["horarios"],
                "paises":      programacion["paises"],
                "navegadores": programacion.get("navegadores", []),
                "viewports":   programacion.get("viewports", []),
                "dispositivo": programacion.get("dispositivo", "local"),
                "modo_excel":  programacion.get("modo_excel", "consecutivo"),
                "modo_mercados": programacion.get("modo_mercados", "consecutivo"),
            })
        else:
            serializable = {
                "fecha_hora": programacion["fecha_hora"].strftime("%Y-%m-%d %H:%M:%S"),
                "paises":      programacion["paises"],
                "navegadores": programacion["navegadores"],
                "viewports":   programacion["viewports"],
            }

        json_path = os.path.join(JSON_DIR, filename)
        with open(json_path, "w", encoding="utf-8") as f:
            json.dump(serializable, f, indent=2, ensure_ascii=False)

        # Sin emojis: este módulo también corre desde el ejecutor headless, donde la
        # consola de Windows usa cp1252 y un ✅ tira UnicodeEncodeError.
        print(f"Programacion guardada en {json_path}")
        return True
    except Exception as e:
        print(f"Error guardando programacion: {e}")
        return False

def cargar_programacion(filename="programacion_test.json"):
    """Carga la programación desde archivo JSON. Retorna dict con tipo='semanal' o None."""
    try:
        json_path = os.path.join(JSON_DIR, filename)
        if not os.path.exists(json_path):
            return None
        with open(json_path, "r", encoding="utf-8") as f:
            data = json.load(f)

        if data.get("tipo") == "semanal":
            out = dict(data)
            out.update({
                "tipo":        "semanal",
                "modo_tarea":  data.get("modo_tarea", "leads"),
                "horarios":    data["horarios"],
                "paises":      data["paises"],
                "navegadores": data.get("navegadores", []),
                "viewports":   data.get("viewports", []),
                "dispositivo": data.get("dispositivo", "local"),
                "modo_excel":  data.get("modo_excel", "consecutivo"),
                "modo_mercados": data.get("modo_mercados", "consecutivo"),
            })
            return out

        return None
    except Exception as e:
        print(f"Error cargando programación ({filename}): {e}")
        return None

def limpiar_programacion(filename="programacion_test.json"):
    """Elimina el archivo de programación de carpeta json/"""
    try:
        json_path = os.path.join(JSON_DIR, filename)
        if os.path.exists(json_path):
            os.remove(json_path)
            print(f"Archivo {filename} eliminado")
        return True
    except Exception as e:
        print(f"Error limpiando programación ({filename}): {e}")
        return False