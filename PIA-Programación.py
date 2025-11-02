from __future__ import annotations
import json
import os
import csv
import sqlite3
from datetime import datetime, date, timedelta
from typing import Dict, List, Optional, Tuple, Any
 
# ---- Intento import para exportar Excel con formato ----
try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Side, Font
    OPENPYXL_OK = True
except Exception:
    OPENPYXL_OK = False
 
# ========= Constantes y tipos =========
 
ARCHIVO_BD = "sistema_coworking.db"
FORMAT_FECHA = "%d/%m/%Y"  # Entrada/Salida para usuarios
TURNOS = ("MATUTINO", "VESPERTINO", "NOCTURNO")
ESTADO_RESERVA = ("ACTIVA", "CANCELADA") # NUEVA CONSTANTE PARA ESTADO
 
# Conexión global para SQLite
db_conn: Optional[sqlite3.Connection] = None
 
# Estructuras de datos auxiliares (se poblan desde la BD)
estado_auxiliar = {
    "clientes": [],    # Lista de dicts {id, nombre, apellidos}
    "salas": [],       # Lista de dicts {id, nombre, cupo}
}
 
# ========= Utilidades generales =========
 
def normalizar_fecha_user_to_iso(fecha_str: str) -> str:
    """Convierte 'dd/mm/yyyy' a 'YYYY-MM-DD' (iso). Lanza ValueError si no es válida."""
    dt = datetime.strptime(fecha_str, FORMAT_FECHA).date()
    return dt.isoformat()
 
def iso_to_user(iso: str) -> str:
    """Convierte 'YYYY-MM-DD' a 'dd/mm/yyyy'."""
    return datetime.strptime(iso, "%Y-%m-%d").strftime(FORMAT_FECHA)
 
def hoy() -> date:
    return date.today()
 
def leer_entero(msg: str, minimo: Optional[int]=None, maximo: Optional[int]=None) -> int:
    while True:
        try:
            n = int(input(msg).strip())
            if minimo is not None and n < minimo:
                print(f"→ Debe ser ≥ {minimo}")
                continue
            if maximo es not None and n > maximo:
                print(f"→ Debe ser ≤ {maximo}")
                continue
            return n
        except ValueError:
            print("→ Ingresa un número válido.")
 
def confirmar(msg: str) -> bool:
    resp = input(f"{msg} [s/n]: ").strip().lower()
    return resp in ("s", "si", "sí")
 
def generar_id(prefix: str) -> str:
    """
    Genera IDs tipo C0001, S0007, etc. consultando el último número
    en la base de datos para el prefijo dado.
    """
    global db_conn
    if not db_conn:
        return f"{prefix}0001" # Fallback si no hay conexión
        
    try:
        if prefix == "C":
            cursor = db_conn.execute("SELECT MAX(SUBSTR(id, 2)) FROM clientes WHERE id LIKE 'C%'")
        elif prefix == "S":
            cursor = db_conn.execute("SELECT MAX(SUBSTR(id, 2)) FROM salas WHERE id LIKE 'S%'")
        else:
            return f"{prefix}0001"
 
        max_n_str = cursor.fetchone()[0]
        max_n = int(max_n_str) if max_n_str else 0
        return f"{prefix}{(max_n+1):04d}"
    except Exception as e:
        print(f"Error al generar ID: {e}")
        return f"{prefix}0001" # Fallback
 
def generar_folio_reserva(fecha_iso: str) -> str:
    """Genera Folio tipo R-YYYYMMDD-#### correlativo por fecha, consultando la BD."""
    global db_conn
    if not db_conn:
        return f"R-{fecha_iso.replace('-', '')}-0001"
        
    ymd = fecha_iso.replace("-", "")
    try:
        # Busca el máximo correlativo (últimos 4 dígitos del folio) para esa fecha
        cursor = db_conn.execute(
            "SELECT MAX(CAST(SUBSTR(folio, 12) AS INTEGER)) FROM reservas WHERE fecha = ?", 
            (fecha_iso,)
        )
        max_corr = cursor.fetchone()[0]
        next_corr = (max_corr or 0) + 1
        return f"R-{ymd}-{next_corr:04d}"
    except Exception as e:
        print(f"Error al generar folio: {e}")
        return f"R-{ymd}-0001"
 
def pausar():
    input("\nPresiona ENTER para continuar...")
 
# ========= Persistencia (SQLite) =========
 
def _init_db():
    """Crea las tablas si no existen e inicializa la conexión."""
    global db_conn
    try:
        db_conn = sqlite3.connect(ARCHIVO_BD)
        db_conn.row_factory = sqlite3.Row # Para acceder a columnas por nombre
        cursor = db_conn.cursor()
        
        # Tabla Clientes
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS clientes (
                id TEXT PRIMARY KEY,
                nombre TEXT NOT NULL,
                apellidos TEXT NOT NULL
            )
        """)
        # Tabla Salas
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS salas (
                id TEXT PRIMARY KEY,
                nombre TEXT NOT NULL,
                cupo INTEGER NOT NULL
            )
        """)
        # Tabla Reservas (MODIFICADA: Agrega columna 'estado')
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS reservas (
                folio TEXT PRIMARY KEY,
                fecha TEXT NOT NULL,
                turno TEXT NOT NULL,
                sala_id TEXT NOT NULL,
                cliente_id TEXT NOT NULL,
                evento TEXT NOT NULL,
                estado TEXT NOT NULL DEFAULT 'ACTIVA', 
                UNIQUE(fecha, turno, sala_id, estado), -- La restricción de unicidad es ahora por turno, sala, fecha Y estado
                FOREIGN KEY(sala_id) REFERENCES salas(id),
                FOREIGN KEY(cliente_id) REFERENCES clientes(id)
            )
        """)
        db_conn.commit()
        print("✔ Base de datos SQLite inicializada o cargada.")
    except Exception as e:
        print(f" Error al inicializar la base de datos: {e}")
        if db_conn:
            db_conn.close()
            db_conn = None
 
def cargar_estado():
    _init_db()
    if not db_conn:
        return
    try:
        cursor = db_conn.execute("SELECT id, nombre, apellidos FROM clientes ORDER BY apellidos, nombre")
        estado_auxiliar["clientes"] = [dict(row) for row in cursor.fetchall()]
        
        cursor = db_conn.execute("SELECT id, nombre, cupo FROM salas ORDER BY id")
        estado_auxiliar["salas"] = [dict(row) for row in cursor.fetchall()]
        print("✔ Datos auxiliares (clientes/salas) cargados en memoria.")
    except Exception as e:
        print(f"Error al cargar datos auxiliares: {e}")
 
def guardar_estado():
    global db_conn
    if db_conn:
        try:
            db_conn.commit()
            db_conn.close()
            db_conn = None
            print(f"✔ Conexión a {ARCHIVO_BD} cerrada y cambios guardados.")
        except Exception as e:
            print(f" Error al guardar y cerrar la BD: {e}")
 
# ========= Búsquedas / Listados =========
 
def mostrar_clientes():
    print("\n-- CLIENTES REGISTRADOS (Alfabético por apellidos) --")
    clientes = estado_auxiliar["clientes"]
    if not clientes:
        print("No hay clientes registrados.")
        return
    print("=" * 70)
    print(f"{'ID':<6} | {'APELLIDOS':<30} | {'NOMBRE':<30}")
    print("=" * 70)
    for c in clientes:
        apellidos = (c.get("apellidos") or "").upper()
        nombre = c.get("nombre") or ""
        print(f'{c["id"]:<6} | {apellidos:<30} | {nombre:<30}')
    print("=" * 70)
 
def mostrar_salas_disponibles(fecha_iso: str) -> List[Dict]:
    global db_conn
    if not db_conn:
        return []
    print("\n-- SALAS CON TURNOS DISPONIBLES --")
    salas_db = estado_auxiliar["salas"]
    disponibles = []
    cursor = db_conn.execute("SELECT sala_id, turno FROM reservas WHERE fecha = ? AND estado = 'ACTIVA'", (fecha_iso,))
    ocupadas = {(row['sala_id'], row['turno']) for row in cursor.fetchall()}
    for s in salas_db:
        libres = [t for t in TURNOS if (s["id"], t) not in ocupadas]
        if libres:
            disponibles.append((s, libres))
    if not disponibles:
        print("No hay salas con turnos disponibles para esa fecha.")
        return []
    print("=" * 60)
    print(f"{'ID':<6} | {'SALA':<20} | {'CUPO':<6} | {'TURNOS LIBRES':<20}")
    print("=" * 60)
    for s, libres in disponibles:
        print(f'{s["id"]:<6} | {s["nombre"]:<20} | {s["cupo"]:<6} | {", ".join(libres):<20}')
    print("=" * 60)
    return [s for s, _ in disponibles]
 
def turnos_libres_de_sala(sala_id: str, fecha_iso: str) -> List[str]:
    global db_conn
    if not db_conn:
        return list(TURNOS)
    cursor = db_conn.execute(
        "SELECT turno FROM reservas WHERE sala_id = ? AND fecha = ? AND estado = 'ACTIVA'", 
        (sala_id, fecha_iso)
    )
    ocupados = {row['turno'] for row in cursor.fetchall()}
    return [t for t in TURNOS if t not in ocupados]
 
def existe_cliente(cid: str) -> bool:
    global db_conn
    if not db_conn:
        return False
    cursor = db_conn.execute("SELECT 1 FROM clientes WHERE id = ?", (cid,))
    return cursor.fetchone() is not None
 
def existe_sala(sid: str) -> bool:
    global db_conn
    if not db_conn:
        return False
    cursor = db_conn.execute("SELECT 1 FROM salas WHERE id = ?", (sid,))
    return cursor.fetchone() is not None
 
def buscar_reservas_por_fecha(fecha_iso: str) -> List[Dict]:
    global db_conn
    if not db_conn:
        return []
    cursor = db_conn.execute("SELECT * FROM reservas WHERE fecha = ? AND estado = 'ACTIVA' ORDER BY sala_id, turno", (fecha_iso,))
    return [dict(row) for row in cursor.fetchall()]
 
# ========= Helpers de selección con reintentos =========
 
def _rango_fechas_input() -> Optional[Tuple[str, str]]:
    while True:
        try:
            f_ini = input(f"Fecha de inicio ({FORMAT_FECHA}): ").strip()
            f_fin = input(f"Fecha de fin ({FORMAT_FECHA}): ").strip()
            ini_iso = normalizar_fecha_user_to_iso(f_ini)
            fin_iso = normalizar_fecha_user_to_iso(f_fin)
            if ini_iso > fin_iso:
                print("La fecha de inicio no puede ser posterior a la fecha de fin.")
                continue
            return ini_iso, fin_iso
        except ValueError:
            print(" Una o ambas fechas son inválidas. Intenta de nuevo.")
 
def _elegir_cliente_interactivo() -> Optional[str]:
    while True:
        mostrar_clientes()
        if not estado_auxiliar["clientes"]:
            return None
        cid = input("Clave del cliente (o ENTER para cancelar): ").strip().upper()
        if not cid:
            return None
        if existe_cliente(cid):
            return cid
        print("Clave inválida. Intenta otra.\n")
 
def _elegir_sala_interactivo(fecha_iso: str) -> Optional[str]:
    while True:
        salas_disponibles = mostrar_salas_disponibles(fecha_iso)
        if not salas_disponibles:
            return None
        sid = input("Elige ID de sala (o ENTER para cancelar): ").strip().upper()
        if not sid:
            return None
        if existe_sala(sid) and turnos_libres_de_sala(sid, fecha_iso):
            return sid
        print(" Sala inválida o sin turnos libres. Intenta otra.\n")
 
def _elegir_turno_interactivo(sid: str, fecha_iso: str) -> Optional[str]:
    while True:
        libres = turnos_libres_de_sala(sid, fecha_iso)
        if not libres:
            print(" Ya no hay turnos libres para esa sala/fecha.")
            return None
        print(f"Turnos disponibles: {', '.join(libres)}")
        turno = input("Selecciona turno (o ENTER para cancelar): ").strip().upper()
        if not turno:
            return None
        if turno in libres:
            return turno
        print(" Turno inválido. Intenta otra vez.\n")
 
# ========= Opciones del Menú =========
 
def registrar_cliente():
    global db_conn
    if not db_conn:
        print(" Error de conexión a la base de datos.")
        return
    print("\n=== Registrar nuevo cliente ===")
    nombre = input("Nombre: ").strip()
    apellidos = input("Apellidos: ").strip()
    cid = generar_id("C")
    try:
        db_conn.execute(
            "INSERT INTO clientes (id, nombre, apellidos) VALUES (?, ?, ?)",
            (cid, nombre, apellidos)
        )
        db_conn.commit()
        cursor = db_conn.execute("SELECT id, nombre, apellidos FROM clientes ORDER BY apellidos, nombre")
        estado_auxiliar["clientes"] = [dict(row) for row in cursor.fetchall()]
        print(f"✔ Cliente registrado con ID: {cid}")
    except Exception as e:
        print(f" Error al registrar cliente en BD: {e}")
 
def registrar_sala():
    global db_conn
    if not db_conn:
        print(" Error de conexión a la base de datos.")
        return
    print("\n=== Registrar nueva sala ===")
    nombre = input("Nombre de la sala: ").strip()
    cupo = leer_entero("Cupo de la sala: ", minimo=1)
    sid = generar_id("S")
    try:
        db_conn.execute(
            "INSERT INTO salas (id, nombre, cupo) VALUES (?, ?, ?)",
            (sid, nombre, cupo)
        )
        db_conn.commit()
        cursor = db_conn.execute("SELECT id, nombre, cupo FROM salas ORDER BY id")
        estado_auxiliar["salas"] = [dict(row) for row in cursor.fetchall()]
        print(f"✔ Sala registrada con ID: {sid}")
    except Exception as e:
        print(f" Error al registrar sala en BD: {e}")
 
def registrar_reservacion():
    global db_conn
    if not db_conn:
        print(" Error de conexión a la base de datos.")
        return
    print("\n=== Registrar reservación de sala ===")
    cid = _elegir_cliente_interactivo()
    if not cid:
        print("Operación cancelada.")
        return
    while True:
        f_str = input(f"Fecha a reservar (formato {FORMAT_FECHA}). Debe ser ≥ dentro de 2 días: ").strip()
        try:
            iso = normalizar_fecha_user_to_iso(f_str)
            dt = datetime.strptime(iso, "%Y-%m-%d").date()
            if dt < (hoy() + timedelta(days=2)):
                print(" La fecha debe ser al menos dos días posterior a la fecha actual del sistema.")
                continue
            if dt.weekday() == 6:
                print("No se pueden hacer reservaciones los domingos.")
                continue
            break
        except ValueError:
            print(" Fecha inválida. Intenta de nuevo.")
            continue
    sid = _elegir_sala_interactivo(iso)
    if not sid:
        print("Operación cancelada.")
        return
    turno = _elegir_turno_interactivo(sid, iso)
    if not turno:
        print("Operación cancelada.")
        return
    while True:
        evento = input("Nombre del evento: ").strip()
        if evento and evento.replace(" ", ""):
            break
        print(" El nombre del evento no puede omitirse.")
    folio = generar_folio_reserva(iso)
    try:
        db_conn.execute(
            "INSERT INTO reservas (folio, fecha, turno, sala_id, cliente_id, evento, estado) VALUES (?, ?, ?, ?, ?, ?, 'ACTIVA')",
            (folio, iso, turno, sid, cid, evento)
        )
        db_conn.commit()
        print(f"✔ Reservación creada. Folio: {folio}")
    except sqlite3.IntegrityError:
        print(" Error: Ese turno se ocupó o ya existía la reserva activa (colisión). Intenta otro.")
    except Exception as e:
        print(f" Error al registrar reservación: {e}")
 
def _reservas_en_rango(ini_iso: str, fin_iso: str) -> List[Dict]:
    global db_conn
    if not db_conn:
        return []
    cursor = db_conn.execute(
        "SELECT * FROM reservas WHERE fecha BETWEEN ? AND ? AND estado = 'ACTIVA' ORDER BY fecha, folio", 
        (ini_iso, fin_iso)
    )
    return [dict(row) for row in cursor.fetchall()]
 
def editar_evento():
    global db_conn
    if not db_conn:
        print(" Error de conexión a la base de datos.")
        return
    print("\n=== Editar nombre de evento de una reservación ===")
    rf = _rango_fechas_input()
    if not rf:
        return
    ini, fin = rf
    candidatos = _reservas_en_rango(ini, fin)
    if not candidatos:
        print("No hay eventos activos en ese rango.")
        return
    while True:
        print("\n-- EVENTOS ACTIVOS EN RANGO --")
        print("=" * 90)
        print(f"{'FOLIO':<15} | {'FECHA':<10} | {'CLIENTE':<30} | {'EVENTO':<30}")
        print("=" * 90)
        for r in candidatos:
            cli = next((c for c in estado_auxiliar["clientes"] if c["id"] == r["cliente_id"]), None)
            nombre_cli = f'{(cli.get("apellidos") if cli else "")}, {(cli.get("nombre") if cli else "")}'.strip(", ") if cli else r["cliente_id"]
            print(f'{r["folio"]:<15} | {iso_to_user(r["fecha"]):<10} | {nombre_cli[:30]:<30} | {r["evento"][:30]:<30}')
        print("=" * 90)
        folio = input("Ingresa el FOLIO del evento a modificar (ENTER para cancelar): ").strip().upper()
        if not folio:
            print("Operación cancelada.")
            return
        target = next((x for x in candidatos if x["folio"] == folio), None)
        if not target:
            print(" El folio no pertenece al rango indicado o no existe/no está activo. Intenta de nuevo.\n")
            continue
        nuevo = input("Nuevo nombre del evento: ").strip()
        if not nuevo or not nuevo.replace(" ", ""):
            print(" El nombre no puede omitirse.")
            continue
        try:
            db_conn.execute("UPDATE reservas SET evento = ? WHERE folio = ?", (nuevo, folio))
            db_conn.commit()
            print("✔ Nombre del evento actualizado.")
            return
        except Exception as e:
            print(f" Error al actualizar evento en BD: {e}")
            continue
 
def cancelar_reservacion():
    global db_conn
    if not db_conn:
        print(" Error de conexión a la base de datos.")
        return
    print("\n=== Cancelar una reservación ===")
    rf = _rango_fechas_input()
    if not rf:
        return
    ini, fin = rf
    candidatos = _reservas_en_rango(ini, fin)
    if not candidatos:
        print("No hay reservaciones activas en ese rango para cancelar.")
        return
    while True:
        print("\n-- RESERVACIONES ACTIVAS EN RANGO --")
        print("=" * 90)
        print(f"{'FOLIO':<15} | {'FECHA':<10} | {'CLIENTE':<30} | {'EVENTO':<30}")
        print("=" * 90)
        for r in candidatos:
            cli = next((c for c in estado_auxiliar["clientes"] if c["id"] == r["cliente_id"]), None)
            nombre_cli = f'{(cli.get("apellidos") if cli else "")}, {(cli.get("nombre") if cli else "")}'.strip(", ") if cli else r["cliente_id"]
            print(f'{r["folio"]:<15} | {iso_to_user(r["fecha"]):<10} | {nombre_cli[:30]:<30} | {r["evento"][:30]:<30}')
        print("=" * 90)
        folio = input("Ingresa el *FOLIO* de la reservación a cancelar (ENTER para salir): ").strip().upper()
        if not folio:
            print("Operación cancelada.")
            return
        target = next((x for x in candidatos if x["folio"] == folio), None)
        if not target:
            print(" El folio no pertenece al rango o no existe/no está activo. Intenta de nuevo.\n")
            continue
        fecha_reserva = datetime.strptime(target["fecha"], "%Y-%m-%d").date()
        hoy_mas_dos = hoy() + timedelta(days=2)
        if fecha_reserva < hoy_mas_dos:
            print(f" Error: La reservación para el {iso_to_user(target['fecha'])} no se puede cancelar.")
            print(f" Se requiere una anticipación de al menos 2 días. Hoy es {hoy().strftime(FORMAT_FECHA)}")
            continue
        if confirmar(f"¿Deseas *CANCELAR* la reservación con folio {folio} (Evento: {target['evento']})?"):
            try:
                db_conn.execute("UPDATE reservas SET estado = 'CANCELADA' WHERE folio = ?", (folio,))
                db_conn.commit()
                print(f"✔ Reservación con folio {folio} ha sido *CANCELADA*.")
                print(" La disponibilidad de la sala/turno ha sido recuperada.")
                return
            except Exception as e:
                print(f" Error al cancelar reservación en BD: {e}")
                continue
        else:
            print(" Cancelación rechazada.")
            return
 
def _reporte_lineas(fecha_iso: str) -> List[str]:
    reservas = buscar_reservas_por_fecha(fecha_iso)
    titulo = f"* REPORTE DE RESERVACIONES ACTIVAS PARA EL DÍA {iso_to_user(fecha_iso)}                         *"
    sep = "*" * 80
    filas = [sep, titulo, sep, f"{'SALA':<10}{'CLIENTE':<25}{'EVENTO':<35}{'TURNO':<10}"]
    for r in reservas:
        sala = next((s for s in estado_auxiliar["salas"] if s["id"] == r["sala_id"]), None)
        cli = next((c for c in estado_auxiliar["clientes"] if c["id"] == r["cliente_id"]), None)
        sala_nom = (sala["nombre"] if sala else r["sala_id"])
        ap = (cli.get("apellidos") if cli else "") or ""
        ap_split = ap.split()
        cliente_nom = ap_split[0] if ap_split else ((cli.get("nombre") if cli else r["cliente_id"]) or r["cliente_id"])
        col_sala = f'{sala_nom[:10]:<10}'
        col_cliente = f'{cliente_nom[:25]:<25}'
        col_evento = f'{r["evento"][:35]:<35}'
        col_turno = f'{r["turno"]:<10}'
        filas.append(f"{col_sala}{col_cliente}{col_evento}{col_turno}")
    filas.append(sep)
    filas.append("***** FIN DEL REPORTE                                 *****")
    filas.append(sep)
    return filas
 
def _exportar_json(reservas: List[Dict], ruta: str):
    with open(ruta, mode="w", encoding="utf-8") as archivo_json:
        json.dump(reservas, archivo_json, ensure_ascii=False, indent=4)
 
def _exportar_excel(reservas: List[Dict], ruta: str, fecha_iso: str):
    if not OPENPYXL_OK:
        print(" No se puede exportar a Excel. openpyxl no está instalado.")
        return
    wb = Workbook()
    ws = wb.active
    ws.title = f"Reservas {fecha_iso}"
    headers = ["Folio", "Fecha", "Turno", "Sala ID", "Cliente ID", "Evento", "Estado"]
    for col_num, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_num, value=header)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")
        cell.border = Border(bottom=Side(style="thick"))
    for row_num, reserva in enumerate(reservas, start=2):
        ws.cell(row=row_num, column=1, value=reserva["folio"])
        ws.cell(row=row_num, column=2, value=reserva["fecha"])
        ws.cell(row=row_num, column=3, value=reserva["turno"])
        ws.cell(row=row_num, column=4, value=reserva["sala_id"])
        ws.cell(row=row_num, column=5, value=reserva["cliente_id"])
        ws.cell(row=row_num, column=6, value=reserva["evento"])
        ws.cell(row=row_num, column=7, value=reserva["estado"])
    for col in ws.columns:
        max_length = 0
        col_letter = col[0].column_letter
        for cell in col:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except Exception:
                pass
        adjusted_width = max_length + 2
        ws.column_dimensions[col_letter].width = adjusted_width
    wb.save(ruta)
 
def _exportar_csv(reservas: List[Dict], ruta: str):
    with open(ruta, mode="w", newline="", encoding="utf-8") as archivo_csv:
        escritor = csv.writer(archivo_csv)
        escritor.writerow(["Folio", "Fecha", "Turno", "Sala ID", "Cliente ID", "Evento", "Estado"])
        for reserva in reservas:
            escritor.writerow([
                reserva["folio"],
                reserva["fecha"],
                reserva["turno"],
                reserva["sala_id"],
                reserva["cliente_id"],
                reserva["evento"],
                reserva["estado"]
            ])
 
def consultar_reservaciones():
    print("\n=== Consultar reservaciones activas para una fecha específica ===")
    f_str = input(f"Fecha a consultar ({FORMAT_FECHA}): ").strip()
    try:
        iso = normalizar_fecha_user_to_iso(f_str)
    except ValueError:
        print(" Fecha inválida.")
        return
    reservas = buscar_reservas_por_fecha(iso)
    if not reservas:
        print("No hay reservaciones activas para esa fecha.")
        return
    print()
    for linea in _reporte_lineas(iso):
        print(linea)
    print("\n¿Deseas exportar el reporte?")
    print("1) CSV   2) JSON   3) Excel (formato)   0) No exportar")
    op = input("Elige una opción: ").strip()
    if op == "0" or op == "":
        return
    nombre_base = f"reporte_reservas_{iso.replace('-', '')}"
    try:
        if op == "1":
            ruta = f"{nombre_base}.csv"
            _exportar_csv(reservas, ruta)
            print(f"✔ CSV exportado en: {ruta}")
        elif op == "2":
            ruta = f"{nombre_base}.json"
            _exportar_json(reservas, ruta)
            print(f"✔ JSON exportado en: {ruta}")
        elif op == "3":
            ruta = f"{nombre_base}.xlsx"
            if OPENPYXL_OK:
                _exportar_excel(reservas, ruta, iso)
                print(f"✔ Excel exportado en: {ruta}")
            else:
                print(" openpyxl no está instalado. No se puede exportar a Excel. Ejecuta: pip install openpyxl")
        else:
            print(" Opción de exportación inválida.")
    except Exception as e:
        print(f" Error al exportar: {e}")
 
def salir_del_sistema():
    if confirmar("¿Confirmas que deseas salir? Se guardará el estado actual"):
        guardar_estado()
        print("Hasta luego.")
        return True
    else:
        print("Regresando al menú principal...")
        return False
 
def menu():
    while True:
        print("\n========== MENÚ PRINCIPAL ==========")
        print("1. Registrar reservación")
        print("2. Editar nombre de evento")
        print("3. Consultar reservaciones por fecha")
        print("4. Cancelar reservación")
        print("5. Registrar nuevo cliente")
        print("6. Registrar nueva sala")
        print("7. Salir")
        opcion = input("Selecciona una opción: ").strip()
        if opcion == "1":
            registrar_reservacion()
            pausar()
        elif opcion == "2":
            editar_evento()
            pausar()
        elif opcion == "3":
            consultar_reservaciones()
            pausar()
        elif opcion == "4":
            cancelar_reservacion()
            pausar()
        elif opcion == "5":
            registrar_cliente()
            pausar()
        elif opcion == "6":
            registrar_sala()
            pausar()
        elif opcion == "7":
            if salir_del_sistema():
                break
        else:
            print("Opción inválida.")
            pausar()
 
def main():
    cargar_estado()
    menu()
 
if __name__ == "__main__":
    main()
