from typing import List, Tuple, Optional
import sqlite3
from datetime import datetime, timedelta
import csv
import json
import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
import os
import sys

DB_NAME = "coworking.db"
TURNOS_VALIDOS = {"MATUTINO", "VESPERTINO", "NOCTURNO"}

def get_conn():
    return sqlite3.connect(DB_NAME)

def init_db() -> None:
    nuevo = not os.path.exists(DB_NAME)
    conn = get_conn()
    c = conn.cursor()
    c.execute("""
    CREATE TABLE IF NOT EXISTS clientes(
    client_id INTEGER PRIMARY KEY AUTOINCREMENT,
    nombre TEXT NOT NULL,
    apellidos TEXT NOT NULL
    )
    """)
    c.execute("""
    CREATE TABLE IF NOT EXISTS salas(
    sala_id INTEGER PRIMARY KEY AUTOINCREMENT,
    nombre TEXT NOT NULL,
    cupo INTEGER NOT NULL CHECK (cupo>0)
    )
    """)
    c.execute("""
    CREATE TABLE IF NOT EXISTS reservaciones(
    folio INTEGER PRIMARY KEY AUTOINCREMENT,
    cliente_id INTEGER NOT NULL,
    sala_id INTEGER NOT NULL,
    fecha TEXT NOT NULL,
    turno TEXT NOT NULL,
    nombre_evento TEXT NOT NULL,
    estado TEXT NOT NULL DEFAULT 'ACTIVA',
    FOREIGN KEY(cliente_id) REFERENCES clientes(client_id),
    FOREIGN KEY(sala_id) REFERENCES salas(sala_id)
    )
    """)
    conn.commit()
    conn.close()
    if nuevo:
        print("Base de datos inicializada (estado vacío).")
    else:
        print("Base de datos cargada.")

def parse_date(s: str) -> Optional[datetime]:
    try:
        return datetime.strptime(s, "%m-%d-%Y")
    except Exception:
        return None

def format_date(d: datetime) -> str:
    return d.strftime("%m-%d-%Y")

def hoy_inicio() -> datetime:
    now = datetime.now()
    return now.replace(hour=0, minute=0, second=0, microsecond=0)

def validar_fecha_para_reserva(fecha: datetime) -> Tuple[bool, str, Optional[datetime]]:
    hoy = hoy_inicio()
    dias = (fecha - hoy).days
    if dias < 2:
        return False, "La fecha debe ser al menos dos días después de la fecha actual.", None
    if fecha.weekday() == 6:
        lunes = fecha + timedelta(days=1)
        return False, f"La fecha elegida es domingo. Se propone el lunes {format_date(lunes)}.", lunes
    return True, "", None

def listar_clientes() -> List[Tuple[int, str, str]]:
    conn = get_conn()
    c = conn.cursor()
    c.execute("SELECT client_id, nombre, apellidos FROM clientes ORDER BY apellidos, nombre")
    rows = c.fetchall()
    conn.close()
    return rows

def listar_salas() -> List[Tuple[int, str, int]]:
    conn = get_conn()
    c = conn.cursor()
    c.execute("SELECT sala_id, nombre, cupo FROM salas ORDER BY sala_id")
    rows = c.fetchall()
    conn.close()
    return rows

def existe_cliente(cid: int) -> bool:
    conn = get_conn()
    c = conn.cursor()
    c.execute("SELECT COUNT(*) FROM clientes WHERE client_id=?", (cid,))
    res = c.fetchone()[0] > 0
    conn.close()
    return res

def existe_sala(sid: int) -> bool:
    conn = get_conn()
    c = conn.cursor()
    c.execute("SELECT COUNT(*) FROM salas WHERE sala_id=?", (sid,))
    res = c.fetchone()[0] > 0
    conn.close()
    return res

def turno_disponible(sala_id: int, fecha: str, turno: str) -> bool:
    conn = get_conn()
    c = conn.cursor()
    c.execute("""SELECT COUNT(*) FROM reservaciones
    WHERE sala_id=? AND fecha=? AND turno=? AND estado='ACTIVA'""",
    (sala_id, fecha, turno))
    res = c.fetchone()[0] == 0
    conn.close()
    return res

def registrar_cliente(nombre: str, apellidos: str) -> int:
    conn = get_conn()
    c = conn.cursor()
    c.execute("INSERT INTO clientes(nombre, apellidos) VALUES (?,?)", (nombre.strip(), apellidos.strip()))
    cid = c.lastrowid
    conn.commit()
    conn.close()
    return cid

def registrar_sala(nombre: str, cupo: int) -> int:
    conn = get_conn()
    c = conn.cursor()
    c.execute("INSERT INTO salas(nombre, cupo) VALUES (?,?)", (nombre.strip(), cupo))
    sid = c.lastrowid
    conn.commit()
    conn.close()
    return sid

def registrar_reservacion(cliente_id: int, sala_id: int, fecha: str, turno: str, nombre_evento: str) -> int:
    conn = get_conn()
    c = conn.cursor()
    c.execute("""INSERT INTO reservaciones(cliente_id, sala_id, fecha, turno, nombre_evento)
    VALUES (?,?,?,?,?)""", (cliente_id, sala_id, fecha, turno, nombre_evento.strip()))
    folio = c.lastrowid
    conn.commit()
    conn.close()
    return folio

def consultar_reservaciones_por_fecha(fecha: str) -> List[Tuple[int, int, int, str, str, str]]:
    conn = get_conn()
    c = conn.cursor()
    c.execute("""SELECT folio, cliente_id, sala_id, fecha, turno, nombre_evento
    FROM reservaciones WHERE fecha=? AND estado='ACTIVA' ORDER BY turno, sala_id""", (fecha,))
    rows = c.fetchall()
    conn.close()
    return rows

def editar_nombre_evento(folio: int, nuevo_nombre: str) -> bool:
    conn = get_conn()
    c = conn.cursor()
    c.execute("UPDATE reservaciones SET nombre_evento=? WHERE folio=?", (nuevo_nombre.strip(), folio))
    afect = c.rowcount
    conn.commit()
    conn.close()
    return afect > 0

def cancelar_reservacion(folio: int) -> bool:
    conn = get_conn()
    c = conn.cursor()
    c.execute("UPDATE reservaciones SET estado='CANCELADA' WHERE folio=?", (folio,))
    afect = c.rowcount
    conn.commit()
    conn.close()
    return afect > 0

def exportar_lista(rows: List[Tuple], formato: str, ruta: str) -> None:
    fmt = formato.upper()
    if fmt == "CSV":
        with open(ruta, "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            w.writerow(["Folio", "ClienteID", "SalaID", "Fecha", "Turno", "NombreEvento"])
            for r in rows:
                w.writerow(r)
    elif fmt == "JSON":
        lista = [{"folio": r[0], "cliente_id": r[1], "sala_id": r[2], "fecha": r[3], "turno": r[4], "nombre_evento": r[5]} for r in rows]
        with open(ruta, "w", encoding="utf-8") as f:
            json.dump(lista, f, ensure_ascii=False, indent=4)
    elif fmt == "EXCEL":
        df = pd.DataFrame(rows, columns=["Folio", "ClienteID", "SalaID", "Fecha", "Turno", "NombreEvento"])
        df.to_excel(ruta, index=False, sheet_name="Reservaciones", engine="openpyxl")
        wb = openpyxl.load_workbook(ruta)
        ws = wb["Reservaciones"]
        ws.insert_rows(1)
        ws["A1"] = "Reservaciones"
        ws["A1"].font = Font(bold=True)
        header_font = Font(bold=True)
        center_align = Alignment(horizontal="center", vertical="center")
        thick = Side(border_style="thick")
        bottom_border = Border(bottom=thick)
        for cell in ws[2]:
            cell.font = header_font
            cell.alignment = center_align
            cell.border = bottom_border
        for col in ws.columns:
            max_len = 0
            col_letter = col[0].column_letter
            for cell in col:
                v = "" if cell.value is None else str(cell.value)
                if len(v) > max_len:
                    max_len = len(v)
            ws.column_dimensions[col_letter].width = max_len + 2
        wb.save(ruta)

def mostrar_tabla(rows: List[Tuple], headers: List[str]) -> None:
    if not rows:
        print("No hay registros para mostrar.")
        return
    cols = len(headers)
    widths = [len(h) for h in headers]
    for r in rows:
        for i in range(cols):
            s = "" if r[i] is None else str(r[i])
            if len(s) > widths[i]:
                widths[i] = len(s)
    sep = " | "
    line = sep.join(h.ljust(widths[i]) for i, h in enumerate(headers))
    print(line)
    print("-" * len(line))
    for r in rows:
        print(sep.join((("" if r[i] is None else str(r[i])).ljust(widths[i])) for i in range(cols)))

def pedir_cliente_validado() -> Optional[int]:
    while True:
        clientes = listar_clientes()
        if not clientes:
            print("No hay clientes registrados.")
            return None
        mostrar_tabla([(c[0], c[2], c[1]) for c in clientes], ["ID", "Apellidos", "Nombre"])
        try:
            raw = input("Ingrese la clave de cliente (0 para cancelar): ").strip()
            cid = int(raw)
        except Exception:
            print("Entrada inválida.")
            continue
        if cid == 0:
            return None
        if existe_cliente(cid):
            return cid
        print("Clave no encontrada. Intente de nuevo.")

def pedir_sala_disponible(fecha_str: str, turno: str) -> Optional[int]:
    salas = listar_salas()
    disponibles = [s for s in salas if turno_disponible(s[0], fecha_str, turno)]
    if not disponibles:
        print("No hay salas disponibles para la fecha/turno indicados.")
        return None
    mostrar_tabla([(s[0], s[1], s[2]) for s in disponibles], ["ID", "Nombre", "Cupo"])
    try:
        raw = input("Ingrese la clave de sala (0 para cancelar): ").strip()
        sid = int(raw)
    except Exception:
        print("Entrada inválida.")
        return None
    if sid == 0:
        return None
    if any(s[0] == sid for s in disponibles):
        return sid
    print("Sala no disponible o inexistente.")
    return None

def registrar_reserva_interactivo() -> None:
    cid = pedir_cliente_validado()
    if cid is None:
        return
    fecha_input = input("Fecha (mm-dd-aaaa): ").strip()
    fecha_dt = parse_date(fecha_input)
    if fecha_dt is None:
        print("Formato de fecha inválido.")
        return
    ok, msg, propuesta = validar_fecha_para_reserva(fecha_dt)
    if not ok:
        print(msg)
        if propuesta is None:
            return
        resp = input(f"Acepta la fecha propuesta {format_date(propuesta)}? (S/N): ").strip().upper()
        if resp != "S":
            return
        fecha_dt = propuesta
    fecha_str = format_date(fecha_dt)
    print("Turnos disponibles: Matutino, Vespertino, Nocturno")
    turno = input("Turno: ").strip().upper()
    if turno == "":
        print("Turno requerido.")
        return
    if turno not in TURNOS_VALIDOS:
        print("Turno inválido.")
        return
    sid = pedir_sala_disponible(fecha_str, turno)
    if sid is None:
        return
    nombre_evento = input("Nombre del evento: ").strip()
    if not nombre_evento:
        print("El nombre del evento no puede estar vacío.")
        return
    folio = registrar_reservacion(cid, sid, fecha_str, turno, nombre_evento)
    print(f"Reservación registrada. Folio: {folio}")

def consulta_interactiva() -> None:
    fecha_input = input("Fecha (mm-dd-aaaa) [ENTER = hoy]: ").strip()
    if not fecha_input:
        fecha_str = format_date(hoy_inicio())
    else:
        d = parse_date(fecha_input)
        if d is None:
            print("Fecha inválida.")
            return
        fecha_str = format_date(d)
    filas = consultar_reservaciones_por_fecha(fecha_str)
    mostrar_tabla(filas, ["Folio", "ClienteID", "SalaID", "Fecha", "Turno", "NombreEvento"])
    if filas:
        exp = input("Exportar (CSV/JSON/EXCEL/N): ").strip().upper()
        if exp in ("CSV", "JSON", "EXCEL"):
            ruta = input("Ruta archivo destino (incluya extensión adecuada): ").strip()
            try:
                exportar_lista(filas, exp, ruta)
                print("Exportación realizada.")
            except Exception as e:
                print(f"Error al exportar: {e}")

def editar_interactivo() -> None:
    desde = input("Fecha inicio (mm-dd-aaaa): ").strip()
    hasta = input("Fecha fin (mm-dd-aaaa): ").strip()
    d1 = parse_date(desde)
    d2 = parse_date(hasta)
    if d1 is None or d2 is None or d2 < d1:
        print("Rango de fechas inválido.")
        return
    filas = []
    cur = d1
    while cur <= d2:
        filas.extend(consultar_reservaciones_por_fecha(format_date(cur)))
        cur += timedelta(days=1)
    if not filas:
        print("No hay reservaciones en ese rango.")
        return
    mostrar_tabla([(f[0], f[5], f[3]) for f in filas], ["Folio", "NombreEvento", "Fecha"])
    while True:
        try:
            raw = input("Folio a editar (0 cancelar): ").strip()
            fol = int(raw)
        except Exception:
            print("Entrada inválida.")
            continue
        if fol == 0:
            return
        if any(f[0] == fol for f in filas):
            nuevo = input("Nuevo nombre del evento: ").strip()
            if not nuevo:
                print("El nombre no puede quedar vacío.")
                continue
            if editar_nombre_evento(fol, nuevo):
                print("Nombre actualizado.")
            else:
                print("No se pudo actualizar.")
            return
        else:
            print("Folio no pertenece al listado. Intente de nuevo.")

def cancelar_interactivo() -> None:
    desde = input("Fecha inicio (mm-dd-aaaa): ").strip()
    hasta = input("Fecha fin (mm-dd-aaaa): ").strip()
    d1 = parse_date(desde)
    d2 = parse_date(hasta)
    if d1 is None or d2 is None or d2 < d1:
        print("Rango inválido.")
        return
    filas = []
    cur = d1
    while cur <= d2:
        filas.extend(consultar_reservaciones_por_fecha(format_date(cur)))
        cur += timedelta(days=1)
    if not filas:
        print("No hay reservaciones en ese rango.")
        return
    mostrar_tabla([(f[0], f[5], f[3]) for f in filas], ["Folio", "NombreEvento", "Fecha"])
    while True:
        try:
            fol = int(input("Folio a cancelar (0 cancelar): ").strip())
        except Exception:
            print("Entrada inválida.")
            continue
        if fol == 0:
            return
        filas_dict = {f[0]: f for f in filas}
        if fol not in filas_dict:
            print("Folio no pertenece al listado.")
            continue
        fecha_f = parse_date(filas_dict[fol][3])
        if fecha_f is None:
            print("Fecha del folio inválida.")
            return
        if (fecha_f - hoy_inicio()).days < 2:
            print("No se puede cancelar: debe hacerse con al menos dos días de anticipación.")
            return
        conf = input("Confirmar cancelación (S/N): ").strip().upper()
        if conf == "S":
            if cancelar_reservacion(fol):
                print("Reservación marcada como CANCELADA.")
            else:
                print("No se pudo cancelar.")
            return

def registrar_cliente_interactivo() -> None:
    nombre = input("Nombre: ").strip()
    apellidos = input("Apellidos: ").strip()
    if not nombre or not apellidos:
        print("Nombre y apellidos son requeridos.")
        return
    cid = registrar_cliente(nombre, apellidos)
    print(f"Cliente registrado con ID {cid}.")

def registrar_sala_interactivo() -> None:
    nombre = input("Nombre sala: ").strip()
    if not nombre:
        print("Nombre requerido.")
        return
    try:
        cupo = int(input("Cupo (entero > 0): ").strip())
    except Exception:
        print("Cupo inválido.")
        return
    if cupo <= 0:
        print("Cupo debe ser mayor a 0.")
        return
    sid = registrar_sala(nombre, cupo)
    print(f"Sala registrada con ID {sid}.")

def menu_principal() -> None:
    while True:
        print("\n--- Menú principal ---")
        print("1. Registrar reservación")
        print("2. Editar nombre de evento")
        print("3. Consultar reservaciones por fecha")
        print("4. Cancelar reservación")
        print("5. Registrar cliente")
        print("6. Registrar sala")
        print("7. Salir")
        opt = input("Seleccione opción: ").strip()
        if opt == "1":
            registrar_reserva_interactivo()
        elif opt == "2":
            editar_interactivo()
        elif opt == "3":
            consulta_interactiva()
        elif opt == "4":
            cancelar_interactivo()
        elif opt == "5":
            registrar_cliente_interactivo()
        elif opt == "6":
            registrar_sala_interactivo()
        elif opt == "7":
            conf = input("¿Salir del sistema? (S/N): ").strip().upper()
            if conf == "S":
                print("Saliendo...")
                break
        else:
            print("Opción inválida.")

if __name__ == "__main__":
    try:
        init_db()
        menu_principal()
    except KeyboardInterrupt:
        print("\nEjecución interrumpida por el usuario.")
        sys.exit(0)
