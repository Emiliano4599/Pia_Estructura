import sys
import os
import sqlite3
from sqlite3 import Error
import datetime
import csv
import json
from openpyxl import Workbook
from openpyxl.styles import Font, Border, Side, Alignment

FORMATO_FECHA = "%m-%d-%Y"
FECHA_ACTUAL = datetime.date.today()

def crear_base_de_datos():
    try:
        existe_bd = os.path.exists("reservaciones.db")
        with sqlite3.connect("reservaciones.db") as conn:
            conn.execute("PRAGMA foreign_keys = 1")
            cursor = conn.cursor()

            cursor.execute("""CREATE TABLE IF NOT EXISTS clientes(
                clave_cliente INTEGER PRIMARY KEY,
                nombre TEXT NOT NULL,
                apellido TEXT NOT NULL);""")

            cursor.execute("""CREATE TABLE IF NOT EXISTS salas(
                clave_sala INTEGER PRIMARY KEY,
                nombre_sala TEXT NOT NULL,
                cupo INTEGER NOT NULL);""")

            cursor.execute("""CREATE TABLE IF NOT EXISTS turnos(
                clave_turno INTEGER PRIMARY KEY,
                nombre_turno TEXT NOT NULL);""")

            cursor.execute("""CREATE TABLE IF NOT EXISTS reservaciones(
                folio INTEGER PRIMARY KEY,
                clave_cliente INTEGER NOT NULL,
                clave_sala INTEGER NOT NULL,
                fecha TIMESTAMP,
                clave_turno INTEGER NOT NULL,
                nombre_evento TEXT NOT NULL,
                activa INTEGER NOT NULL DEFAULT 1 CHECK (activa IN (0, 1)),
                FOREIGN KEY(clave_cliente) REFERENCES clientes(clave_cliente),
                FOREIGN KEY(clave_sala) REFERENCES salas(clave_sala),
                FOREIGN KEY(clave_turno) REFERENCES turnos(clave_turno));""")

            cursor.execute("INSERT OR IGNORE INTO turnos VALUES (1, 'Matutino')")
            cursor.execute("INSERT OR IGNORE INTO turnos VALUES (2, 'Vespertino')")
            cursor.execute("INSERT OR IGNORE INTO turnos VALUES (3, 'Nocturno')")

            if not existe_bd:
                print("Se inicia con un estado inicial vacío.")
            else:
                cursor.execute("SELECT COUNT(*) FROM reservaciones;")
                registros = cursor.fetchall()[0][0]
                if registros == 0:
                    print("La base de datos existe pero no contiene reservaciones previas.")
                else:
                    print("Base de datos cargada con reservaciones registradas anteriormente.")
            print("Base de datos y tablas verificadas correctamente.")

    except Error as e:
        print("Error al crear o conectar con la base de datos:", e)
    except Exception:
        print(f"Se produjo el siguiente error: {sys.exc_info()[0]}")
def mostrar_clientes():
    print("\n" + "*" * 80)
    print(f"**{'LISTADO DE CLIENTES':^76}**")
    print("*" * 80)
    print(f"{'CLAVE'.ljust(8)}{'APELLIDO'.ljust(25)}{'NOMBRE'}")
    print("*" * 80)
    try:
        with sqlite3.connect("reservaciones.db") as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT clave_cliente, apellido, nombre FROM clientes ORDER BY apellido;")
            registros = cursor.fetchall()
            if not registros:
                print(f"{'NO HAY CLIENTES REGISTRADOS AÚN' :^80}")
            else:
                for clave, apellido, nombre in registros:
                    print(f"{str(clave).ljust(8)}{apellido.ljust(25)}{nombre}")
    except Error as e:
        print("Error al mostrar los clientes:", e)
    print("*" * 80)

def mostrar_salas():
    print("\n" + "*" * 80)
    print(f"**{'LISTADO DE SALAS':^76}**")
    print("*" * 80)
    print(f"{'CLAVE'.ljust(8)}{'NOMBRE'.ljust(25)}{'CUPO'}")
    print("*" * 80)
    try:
        with sqlite3.connect("reservaciones.db") as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT clave_sala, nombre_sala, cupo FROM salas ORDER BY nombre_sala;")
            registros = cursor.fetchall()
            if not registros:
                print(f"{'NO HAY SALAS REGISTRADAS AÚN' :^80}")
            else:
                for clave, nombre, cupo in registros:
                    print(f"{str(clave).ljust(8)}{nombre.ljust(25)}{str(cupo)}")
    except Error as e:
        print("Error al mostrar las salas:", e)
    print("*" * 80)

def pedir_numero(mensaje):
    while True:
        valor = input(mensaje + " (C para cancelar): ").strip()
        if valor.upper() == "C":
            return None
        try:
            return int(valor)
        except ValueError:
            print("Debes ingresar un número válido.")

def pedir_fecha(mensaje):
    while True:
        valor = input(mensaje + " (C para cancelar, formato mm-dd-aaaa): ").strip()
        if valor.upper() == "C":
            return None
        try:
            fecha = datetime.datetime.strptime(valor, FORMATO_FECHA).date()
            return fecha
        except ValueError:
            print("Formato inválido. Ingrese la fecha en mm-dd-aaaa.")

def registrar_cliente():
    mostrar_clientes()
    while True:
        nombre = input("Ingrese nombre del cliente (C para cancelar): ").strip()
        if nombre.upper() == "C":
            return
        if nombre.replace(" ", "").isalpha():
            break
        print("El nombre solo debe tener letras")

    while True:
        apellido = input("Ingrese apellido del cliente (C para cancelar): ").strip()
        if apellido.upper() == "C":
            return
        if apellido.replace(" ", "").isalpha():
            break
        print("El apellido solo debe tener letras")

    try:
        with sqlite3.connect("reservaciones.db") as conn:
            cursor = conn.cursor()
            nuevo_cliente = (nombre, apellido)
            cursor.execute("INSERT INTO clientes(nombre, apellido) VALUES(?,?)", nuevo_cliente)
            print(f"Se ha registrado al cliente con ID {cursor.lastrowid}")
    except Error as e:
        print("Error al registrar cliente:", e)

def registrar_sala():
    mostrar_salas()
    while True:
        nombre = input("Ingrese nombre de la sala (C para cancelar): ").strip()
        if nombre.upper() == "C":
            return
        if nombre:
            break
        print("El nombre no puede estar vacío")

    while True:
        valor = input("Ingrese cupo de la sala (C para cancelar): ").strip()
        if valor.upper() == "C":
            return
        try:
            cupo = int(valor)
            if cupo > 0:
                break
            print("El cupo debe ser mayor a cero")
        except ValueError:
            print("El cupo debe ser un número entero")

    try:
        with sqlite3.connect("reservaciones.db") as conn:
            cursor = conn.cursor()
            nueva_sala = (nombre, cupo)
            cursor.execute("INSERT INTO salas(nombre_sala, cupo) VALUES(?,?)", nueva_sala)
            print(f"Sala registrada correctamente con ID {cursor.lastrowid}")
    except Error as e:
        print("Error al registrar sala:", e)

def registrar_reservacion():
    mostrar_clientes()

    try:
        with sqlite3.connect("reservaciones.db") as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT COUNT(*) FROM clientes;")
            clientes_cuenta = cursor.fetchall()
            if not clientes_cuenta or clientes_cuenta[0][0] == 0:
                print("No hay clientes registrados. Registre uno antes de hacer una reservación.")
                return

            cursor.execute("SELECT COUNT(*) FROM salas;")
            salas_cuenta = cursor.fetchall()
            if not salas_cuenta or salas_cuenta[0][0] == 0:
                print("No hay salas registradas. Registre una antes de hacer una reservación.")
                return
    except Error as e:
        print("Error al verificar datos iniciales:", e)
        return

    while True:
        clave_cliente = pedir_numero("Ingrese la clave del cliente:")
        if clave_cliente is None:
            print("Operación cancelada.")
            return
        with sqlite3.connect("reservaciones.db") as conn:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT clave_cliente, nombre, apellido
                FROM clientes
                WHERE clave_cliente = ?;
            """, (clave_cliente,))
            cliente_reg = cursor.fetchall()

            if cliente_reg:
                cliente = cliente_reg[0]
                break
            else:
                print("Cliente no encontrado. Intente nuevamente.")
                mostrar_clientes()

    while True:
        fecha = pedir_fecha("Ingrese la fecha del evento (mm-dd-aaaa):")
        if fecha is None:
            print("Operación cancelada.")
            return

        if fecha <= FECHA_ACTUAL + datetime.timedelta(days=1):
            print("La fecha debe ser al menos 2 días después de la fecha actual.")
            continue

        if fecha.weekday() == 6:
            fecha_lunes = fecha + datetime.timedelta(days=1)
            print(f"No se pueden realizar reservaciones los domingos.")
            print(f"Se propone el lunes {fecha_lunes.strftime(FORMATO_FECHA)}.")
            aceptar = input("¿Desea aceptar esta fecha? (S/N): ").strip().lower()
            if aceptar in ("s", "si"):
                fecha = fecha_lunes
                break
            else:
                print("Ingrese otra fecha que cumpla las condiciones.")
                continue
        break

    mostrar_salas()
    while True:
        clave_sala = pedir_numero("Ingrese la clave de la sala:")
        if clave_sala is None:
            print("Operación cancelada.")
            return

        with sqlite3.connect("reservaciones.db") as conn:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT clave_sala, nombre_sala, cupo
                FROM salas
                WHERE clave_sala = ?;
            """, (clave_sala,))
            sala_reg = cursor.fetchall()

        if sala_reg:
            sala = sala_reg[0]
            break
        else:
            print("Sala no encontrada. Intente nuevamente.")
            mostrar_salas()

    while True:
        nombre_evento = input("Ingrese el nombre del evento (C para cancelar): ").strip()
        if nombre_evento.upper() == "C":
            print("Operación cancelada.")
            return
        if nombre_evento:
            break
        print("El nombre del evento no puede estar vacío.")

    try:
        with sqlite3.connect("reservaciones.db",
            detect_types=sqlite3.PARSE_DECLTYPES | sqlite3.PARSE_COLNAMES) as conn:
            cursor = conn.cursor()

            cursor.execute("""SELECT clave_cliente, nombre, apellido FROM clientes
                           WHERE clave_cliente = ?;""", (clave_cliente,))
            clientes = cursor.fetchall()
            if not clientes:
                print("Cliente no se ha encontrado. Intente nuevamente o registre el cliente.")
                return
            cliente = clientes[0]

            cursor.execute("""SELECT clave_sala, nombre_sala, cupo FROM salas
                           WHERE clave_sala = ?;""", (clave_sala,))
            salas = cursor.fetchall()
            if not salas:
                print("Sala no encontrada. Intente nuevamente o registre la sala.")
                return
            sala = salas[0]
            cursor.execute("""SELECT t.clave_turno, t.nombre_turno FROM turnos t
                           WHERE t.clave_turno NOT IN (SELECT r.clave_turno
                           FROM reservaciones r
                           WHERE r.clave_sala = ? AND DATE(r.fecha) = ? AND r.activa = 1);
                           """, (clave_sala, fecha))
            turnos_disponibles = cursor.fetchall()

            if not turnos_disponibles:
                print("No hay turnos disponibles para esa sala en esa fecha.")
                return

            print("\nTurnos disponibles:")
            print("*" * 40)
            print(f"{'N°'.ljust(5)}{'TURNO'}")
            print("*" * 40)
            for indice, turno in enumerate(turnos_disponibles, start=1):
                clave_turno_tmp, nombre_turno_tmp = turno
                print(f"{str(indice).ljust(5)}{nombre_turno_tmp}")
            print("*" * 40)

            while True:
                opcion = pedir_numero("Seleccione el número del turno deseado:")
                if opcion is None:
                    print("Operación cancelada.")
                    return
                if 1 <= opcion <= len(turnos_disponibles):
                    clave_turno = turnos_disponibles[opcion - 1][0]
                    nombre_turno = turnos_disponibles[opcion - 1][1]
                    break
                print("Opción inválida. Intente nuevamente.")

            datos_reservacion = (clave_cliente, clave_sala, fecha, clave_turno, nombre_evento)

            cursor.execute(""" INSERT INTO reservaciones (clave_cliente, clave_sala, fecha, clave_turno, nombre_evento)
                           VALUES (?, ?, ?, ?, ?);""", datos_reservacion)
            conn.commit()
            print(f"\nReservación registrada exitosamente con folio {cursor.lastrowid}.")
            print(f"Cliente: {cliente[2]} {cliente[1]}")
            print(f"Sala: {sala[1]}")
            print(f"Fecha: {fecha.strftime(FORMATO_FECHA)}")
            print(f"Turno: {nombre_turno}")
            print(f"Evento: {nombre_evento}")

    except Error as e:
        print("Error al registrar reservación:", e)
    except Exception:
        print(f"Se produjo un error inesperado: {sys.exc_info()[0]}")

def mostrar_reservacion(registros):
    print("\n" + "*" * 90)
    print(f"**{'RESERVACIONES EN EL RANGO SELECCIONADO':^86}**")
    print("*" * 90)
    print(f"{'FOLIO'.ljust(8)}{'EVENTO'.ljust(30)}{'FECHA'.ljust(15)}{'CLIENTE'.ljust(30)}")
    print("*" * 90)

    if not registros:
        print(f"{'NO HAY RESERVACIONES REGISTRADAS AÚN':^90}")
    else:
        for folio, evento, fecha_str, apellido, nombre, sala in registros:
            try:
                fecha_obj = datetime.datetime.strptime(str(fecha_str), "%Y-%m-%d").date()
                fecha_formateada = fecha_obj.strftime("%m-%d-%Y")
            except ValueError:
                fecha_formateada = str(fecha_str)
            cliente = f"{apellido} {nombre}"
            print(f"{str(folio).ljust(8)}{evento.ljust(30)}{fecha_formateada.ljust(15)}{cliente.ljust(30)}")

    print("*" * 90)

def editar_reservacion():
    try:
        with sqlite3.connect("reservaciones.db") as conn:
            cursor = conn.cursor()

            # Verificar que haya clientes
            cursor.execute("SELECT COUNT(*) FROM clientes;")
            clientes_count = cursor.fetchall()
            if clientes_count == 0:
                print("No hay clientes registrados. Registre uno antes de intentar editar una reservación.")
                return

            # Verificar que haya salas
            cursor.execute("SELECT COUNT(*) FROM salas;")
            salas_count = cursor.fetchall()
            if salas_count == 0:
                print("No hay salas registradas. Registre una antes de intentar editar una reservación.")
                return

            # Verificar que haya reservaciones activas
            cursor.execute("SELECT COUNT(*) FROM reservaciones WHERE activa = 1;")
            reservas_activas = cursor.fetchall()
            if not reservas_activas or reservas_activas[0][0] == 0:
                print("No hay reservaciones activas registradas. Registre una antes de intentar editar.")
                return

            while True:
                fecha_inicio = pedir_fecha("Ingrese fecha de inicio del rango (mm-dd-aaaa):")
                if fecha_inicio is None:
                    print("Operación cancelada.")
                    return
                fecha_fin = pedir_fecha("Ingrese fecha final del rango (mm-dd-aaaa):")
                if fecha_fin is None:
                    print("Operación cancelada.")
                    return
                if fecha_inicio <= fecha_fin:
                    break
                print("La fecha de inicio debe ser menor o igual a la fecha final.")

            iso_inicio = fecha_inicio.strftime("%Y-%m-%d")
            iso_fin = fecha_fin.strftime("%Y-%m-%d")

            cursor.execute("""
                SELECT r.folio, r.nombre_evento, r.fecha, c.apellido, c.nombre, s.nombre_sala
                FROM reservaciones r
                JOIN clientes c ON r.clave_cliente = c.clave_cliente
                JOIN salas s ON r.clave_sala = s.clave_sala
                WHERE r.fecha BETWEEN ? AND ? AND r.activa = 1
                ORDER BY r.fecha;
            """, (iso_inicio, iso_fin))

            registros = cursor.fetchall()
            if not registros:
                print("No hay reservaciones en ese rango de fechas.")
                return

            print("\n" + "*" * 80)
            print(f"{'RESERVACIONES EN EL RANGO SELECCIONADO':^80}")
            print("*" * 80)
            mostrar_reservacion(registros)

            while True:
                folio_elegido = pedir_numero("Ingrese el folio del evento a modificar:")
                if folio_elegido is None:
                    print("Operación cancelada.")
                    return

                resultado = cursor.execute(
                    "SELECT folio, nombre_evento FROM reservaciones WHERE folio = ?;",
                    (folio_elegido,)
                ).fetchall()

                if resultado:
                    fila = resultado[0]
                    break
                print("Debe elegir un folio de la lista mostrada.")
                mostrar_reservacion(registros)

            while True:
                nuevo_nombre = input("Ingrese nuevo nombre del evento (C para cancelar): ").strip()
                if nuevo_nombre.upper() == "C":
                    print("Operación cancelada.")
                    return
                if nuevo_nombre:
                    break
                print("El nombre del evento no puede estar vacío.")

            cursor.execute("UPDATE reservaciones SET nombre_evento = ? WHERE folio = ?;",
                           (nuevo_nombre, folio_elegido))
            conn.commit()
            print(f"Reservación con folio {folio_elegido} actualizada correctamente.")

    except Error as e:
        print("Error al editar reservación:", e)
    except Exception:
        print(f"Se produjo un error inesperado: {sys.exc_info()[0]}")

def cancelar_reservacion():
    try:
        with sqlite3.connect("reservaciones.db") as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT COUNT(*) FROM clientes;")
            clientes_count = cursor.fetchall()
            if not clientes_count or clientes_count[0][0] == 0:
                print("No hay clientes registrados. Registre uno antes de intentar cancelar una reservación.")
                return

            cursor.execute("SELECT COUNT(*) FROM salas;")
            salas_count = cursor.fetchall()
            if not salas_count or salas_count[0][0] == 0:
                print("No hay salas registradas. Registre una antes de intentar cancelar una reservación.")
                return

            cursor.execute("SELECT COUNT(*) FROM reservaciones WHERE activa = 1;")
            reservas_activas = cursor.fetchall()
            if not reservas_activas or reservas_activas[0][0] == 0:
                print("No hay reservaciones activas registradas. No hay nada que cancelar.")
                return

        fecha_inicio = pedir_fecha("Ingrese la fecha de inicio del rango (mm-dd-aaaa):")
        if fecha_inicio is None:
            print("Operación cancelada.")
            return

        if fecha_inicio <= FECHA_ACTUAL + datetime.timedelta(days=1):
            print("\nLa fecha de inicio del rango debe ser al menos dos días después de la fecha actual.")
            return
        fecha_fin = pedir_fecha("Ingrese la fecha final del rango (mm-dd-aaaa):")
        if fecha_fin is None:
            print("Operación cancelada.")
            return

        if fecha_inicio > fecha_fin:
            print("La fecha de inicio no puede ser mayor que la fecha final.")
            return

        with sqlite3.connect("reservaciones.db") as conn:
            cursor = conn.cursor()
            fechas = (fecha_inicio, fecha_fin)
            cursor.execute("""SELECT r.folio, r.nombre_evento, r.fecha, c.apellido, c.nombre, s.nombre_sala
                           FROM reservaciones r
                           JOIN clientes c ON r.clave_cliente = c.clave_cliente
                           JOIN salas s ON r.clave_sala = s.clave_sala
                           WHERE r.fecha BETWEEN ? AND ? AND r.activa = 1
                           ORDER BY r.fecha; """, fechas)
            registros = cursor.fetchall()

        if not registros:
            print("\nNo hay reservaciones activas dentro de ese rango de fechas.")
            return
        print("\n" + "*" * 115)
        print(f"**{'RESERVACIONES EN EL RANGO SELECCIONADO':^111}**")
        print("*" * 115)
        print(f"{'FOLIO'.ljust(8)}{'EVENTO'.ljust(30)}{'FECHA'.ljust(15)}{'CLIENTE'.ljust(35)}{'SALA'.ljust(25)}")
        print("*" * 115)
        for folio, evento, fecha, ape, nom, sala in registros:
            cliente = f"{ape} {nom}"
            try:
                fecha_texto = datetime.datetime.strptime(str(fecha), "%Y-%m-%d").strftime("%m-%d-%Y")
            except ValueError:
                fecha_texto = str(fecha)
            print(f"{str(folio).ljust(8)}{evento.ljust(30)}{fecha_texto.ljust(15)}{cliente.ljust(35)}{sala.ljust(25)}")
        print("*" * 115)

        folios_validos = [fila[0] for fila in registros]

        while True:
            folio = pedir_numero("Ingrese el folio de la reservación a cancelar:")
            if folio is None:
                print("Operación cancelada.")
                return

            if folio not in folios_validos:
                print("El folio ingresado no pertenece al rango mostrado.")
                while True:
                    opcion = input("¿Desea intentar con otro folio? (S/N): ").strip().lower()
                    if opcion in ("s", "si"):
                        break
                    elif opcion in ("n", "no"):
                        print("Operación cancelada.")
                        return
                    else:
                        print("Respuesta inválida. Por favor escriba S o N.")
                continue

            with sqlite3.connect("reservaciones.db") as conn:
                cursor = conn.cursor()
                cursor.execute("SELECT fecha FROM reservaciones WHERE folio = ? AND activa = 1;", (folio,))
                registro = cursor.fetchall()

            if not registro:
                print("No existe una reservación activa con ese folio.")
                opcion = input("¿Desea intentar con otro folio? (S/N): ").strip().lower()
                if opcion not in ("s", "si"):
                    print("Operación cancelada.")
                    return
                continue

            fecha_reservacion = datetime.datetime.strptime(registro[0][0], "%Y-%m-%d").date()
            if fecha_reservacion <= FECHA_ACTUAL + datetime.timedelta(days=1):
                print(f"No se puede cancelar la reservación del {fecha_reservacion.strftime(FORMATO_FECHA)}.")
                print("Debe hacerse con al menos dos días de anticipación.")
                opcion = input("¿Desea intentar con otro folio? (S/N): ").strip().lower()
                if opcion not in ("s", "si"):
                    print("Operación cancelada.")
                    return
                continue
            break

        with sqlite3.connect("reservaciones.db") as conn:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT r.folio, r.nombre_evento, r.fecha, c.apellido, c.nombre, s.nombre_sala, t.nombre_turno
                FROM reservaciones r
                JOIN clientes c ON r.clave_cliente = c.clave_cliente
                JOIN salas s ON r.clave_sala = s.clave_sala
                JOIN turnos t ON r.clave_turno = t.clave_turno
                WHERE r.folio = ?;
            """, (folio,))
            detalle = cursor.fetchall()   # 👈 aquí el cambio

        if not detalle:
            print("No se encontró la información de esa reservación.")
            return

        print("\n" + "*" * 115)
        print(f"**{'DETALLE DE LA RESERVACIÓN A CANCELAR':^111}**")
        print("*" * 115)
        print(f"{'FOLIO'.ljust(8)}{'EVENTO'.ljust(20)}{'FECHA'.ljust(15)}{'CLIENTE'.ljust(35)}{'SALA'.ljust(25)}{'TURNO'}")
        print("*" * 115)
        for folio_d, evento, fecha_d, ape, nom, sala, turno in detalle:
            cliente_completo = f"{ape} {nom}"
            try:
                fecha_texto = datetime.datetime.strptime(str(fecha_d), "%Y-%m-%d").strftime("%m-%d-%Y")
            except ValueError:
                fecha_texto = str(fecha_d)
            print(f"{str(folio_d).ljust(8)}{evento.ljust(20)}{fecha_texto.ljust(15)}{cliente_completo.ljust(35)}{sala.ljust(25)}{turno}")
        print("*" * 115)

        while True:
            confirmar = input(f"¿Seguro que desea cancelar la reservación con folio {folio}? (S/N): ").strip().lower()
            if confirmar in ("s", "si"):
                break
            elif confirmar in ("n", "no"):
                print("Operación cancelada por el usuario.")
                return
            else:
                print("Respuesta inválida. Por favor escriba S o N.")

        with sqlite3.connect("reservaciones.db") as conn:
            cursor = conn.cursor()
            cursor.execute("UPDATE reservaciones SET activa = 0 WHERE folio = ?;", (folio,))
            if cursor.rowcount == 0:
                print("No se encontró una reservación activa con ese folio.")
                return
            conn.commit()
            print(f"Reservación con folio {folio} ha sido cancelada correctamente.")

    except Error as e:
        print("Error al cancelar la reservación:", e)
    except Exception:
        print(f"Se produjo un error inesperado: {sys.exc_info()[0]}")

def consultar_reservaciones():
    try:
        with sqlite3.connect("reservaciones.db") as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT COUNT(*) FROM clientes;")
            clientes_count = cursor.fetchall()
            if not clientes_count or clientes_count[0][0] == 0:
                print("No hay clientes registrados. Registre uno antes de consultar reservaciones.")
                return

            cursor.execute("SELECT COUNT(*) FROM salas;")
            salas_count = cursor.fetchall()
            if not salas_count or salas_count[0][0] == 0:
                print("No hay salas registradas. Registre una antes de consultar reservaciones.")
                return

            cursor.execute("SELECT COUNT(*) FROM reservaciones WHERE activa = 1;")
            reservas_activas = cursor.fetchall()
            if not reservas_activas or reservas_activas[0][0] == 0:
                print("No hay reservaciones activas para consultar.")
                return

            while True:
                valor = input("Ingrese la fecha a consultar (mm-dd-aaaa, Enter = fecha actual): ").strip()
                if not valor:
                    fecha = FECHA_ACTUAL
                    break
                try:
                    fecha = datetime.datetime.strptime(valor, FORMATO_FECHA).date()
                    break
                except ValueError:
                    print("Formato inválido. Intente de nuevo.")

            cursor.execute("""
                SELECT
                    r.folio,
                    s.nombre_sala,
                    c.apellido,
                    c.nombre,
                    r.nombre_evento,
                    t.nombre_turno
                FROM reservaciones r
                JOIN clientes c ON r.clave_cliente = c.clave_cliente
                JOIN salas s ON r.clave_sala = s.clave_sala
                JOIN turnos t ON r.clave_turno = t.clave_turno
                WHERE DATE(r.fecha) = ? AND r.activa = 1
                ORDER BY s.nombre_sala, t.clave_turno;
            """, (fecha,))
            registros = cursor.fetchall()

            print("\n" + "*" * 100)
            print(f"{'REPORTE DE RESERVACIONES PARA EL DÍA ' + fecha.strftime(FORMATO_FECHA):^96}")
            print("*" * 100)
            print(f"{'SALA'.ljust(20)}{'CLIENTE'.ljust(30)}{'EVENTO'.ljust(30)}{'TURNO'.ljust(15)}")
            print("*" * 100)

            if not registros:
                print("No hay reservaciones registradas para esta fecha.".center(100))
                print("*" * 100)
                return
            else:
                for folio, sala, apellido, nombre, evento, turno in registros:
                    cliente = f"{apellido} {nombre}"
                    print(f"{sala.ljust(20)}{cliente.ljust(30)}{evento.ljust(30)}{turno.ljust(15)}")
                print("*" * 100)
                print(f"{'FIN DEL REPORTE':^96}")
                print("*" * 100)

        while True:
            print("\nOpciones de exportación:")
            print("1.- Exportar a CSV")
            print("2.- Exportar a JSON")
            print("3.- Exportar a Excel")
            opcion = input("Seleccione una opción o presione C para cancelar: ").strip().upper()

            base_nombre = f"reporte_{fecha.strftime('%m-%d-%Y')}"

            if opcion == "1":
                with open(f"{base_nombre}.csv", "w", newline='', encoding="utf-8") as archivo_csv:
                    writer = csv.writer(archivo_csv)
                    writer.writerow(["Sala", "Cliente", "Evento", "Turno"])
                    for _, sala, apellido, nombre, evento, turno in registros:
                        cliente = f"{apellido} {nombre}"
                        writer.writerow([sala, cliente, evento, turno])
                print(f"Archivo CSV generado correctamente: {base_nombre}.csv")
                break

            elif opcion == "2":
                data_json = []
                for _, sala, apellido, nombre, evento, turno in registros:
                    data_json.append({
                        "sala": sala,
                        "cliente": f"{apellido} {nombre}",
                        "evento": evento,
                        "turno": turno,
                    })
                with open(f"{base_nombre}.json", "w", encoding="utf-8") as archivo_json:
                    json.dump(data_json, archivo_json, ensure_ascii=False, indent=4)
                print(f"Archivo JSON generado correctamente: {base_nombre}.json")
                break

            elif opcion == "3":
                nombre_archivo = f"reporte_{fecha.strftime('%m-%d-%Y')}.xlsx"
                libro = Workbook()
                hoja = libro.active
                hoja.title = "Reservaciones"

                hoja.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
                celda_titulo = hoja.cell(row=1, column=1)
                celda_titulo.value = f"Reporte de reservaciones del {fecha.strftime('%m-%d-%Y')}"
                celda_titulo.font = Font(bold=True, size=14)
                celda_titulo.alignment = Alignment(horizontal="center", vertical="center")

                encabezados = ["Sala", "Cliente", "Evento", "Turno"]
                fila_encabezado = 3
                negrita = Font(bold=True)
                borde_grueso = Border(bottom=Side(border_style="thick", color="000000"))
                centrado = Alignment(horizontal="center", vertical="center")

                for col, encabezado in enumerate(encabezados, start=1):
                    celda = hoja.cell(row=fila_encabezado, column=col)
                    celda.value = encabezado
                    celda.font = negrita
                    celda.border = borde_grueso
                    celda.alignment = centrado

                fila = fila_encabezado + 1
                for _, sala, apellido, nombre, evento, turno in registros:
                    cliente = f"{apellido} {nombre}"
                    hoja.cell(row=fila, column=1).value = sala
                    hoja.cell(row=fila, column=2).value = cliente
                    hoja.cell(row=fila, column=3).value = evento
                    hoja.cell(row=fila, column=4).value = turno

                    for col in range(1, 5):
                        hoja.cell(row=fila, column=col).alignment = centrado
                    fila += 1

                for col in range(1, 5):
                    hoja.column_dimensions[hoja.cell(row=fila_encabezado, column=col).column_letter].width = 25

                libro.save(nombre_archivo)
                print(f"Reservaciones exportadas correctamente a '{nombre_archivo}'.")

            elif opcion == "C":
                print("Operación cancelada.")
                break
            else:
                print("Ingrese una opción válida.")

    except Error as e:
        print("Error al consultar reservaciones:", e)
    except Exception:
        print(f"Se produjo un error inesperado: {sys.exc_info()[0]}")

def menu_principal():
    while True:
        print("\n" + "*"*70)
        print("MENU PRINCIPAL".center(70))
        print("*"*70)
        print("1 : Registrar la reservación de una sala")
        print("2 : Editar el nombre del evento de una reservación ya hecha")
        print("3 : Consultar las reservaciones existentes para una fecha específica")
        print("4 : Cancelar una reservación")
        print("5 : Registrar a un nuevo cliente ")
        print("6 : Registrar una sala")
        print("7 : Salir")
        print("*"*70)
        try:
            opcion = int(input("Elige una opción: "))
        except ValueError:
            print("Debes ingresar un número válido.")
            continue

        if opcion == 1:
            registrar_reservacion()
        elif opcion == 2:
            editar_reservacion()
        elif opcion == 3:
            consultar_reservaciones()
        elif opcion == 4:
            cancelar_reservacion()
        elif opcion == 5:
            registrar_cliente()
        elif opcion == 6:
            registrar_sala()
        elif opcion == 7:
            while True:
                confirmar = input("¿Seguro que quieres salir? (S/N): ").strip().lower()
                if confirmar in ("s", "si"):
                    print("Gracias por usar el programa, hasta luego")
                    exit()
                elif confirmar in ("n", "no"):
                    print("Operación cancelada. Regresando al menú.")
                    break
                else:
                    print("Respuesta inválida. Escribe S o N.")
        else:
            print("Ingrese una opción del menú")

crear_base_de_datos()
menu_principal()