import sqlite3
import datetime
import sys
import pandas as pd
import json
import openpyxl
from openpyxl.styles import Font, Border, Side, Alignment
from sqlite3 import Error
import os

archivo_db = "reservas_cowork_total.db"
formato_fecha = "%m-%d-%Y"

def preparar_db():
    db_ya_existe = os.path.exists(archivo_db)
    
    try:
        with sqlite3.connect(archivo_db) as conexion:
            conexion.execute("PRAGMA foreign_keys = 1")
            cursor = conexion.cursor()

            cursor.execute("""
                CREATE TABLE IF NOT EXISTS Clientes (
                    cliente_id INTEGER PRIMARY KEY,
                    nombre TEXT NOT NULL,
                    apellidos TEXT NOT NULL
                )
            """)

            cursor.execute("""
                CREATE TABLE IF NOT EXISTS Salas (
                    sala_id INTEGER PRIMARY KEY,
                    nombre TEXT NOT NULL,
                    cupo INTEGER NOT NULL
                )
            """)

            cursor.execute("""
                CREATE TABLE IF NOT EXISTS Reservaciones (
                    reserva_id INTEGER PRIMARY KEY,
                    cliente_id_fk INTEGER NOT NULL,
                    sala_id_fk INTEGER NOT NULL,
                    nombre_evento TEXT NOT NULL,
                    fecha timestamp NOT NULL,
                    turno TEXT NOT NULL,
                    estado TEXT NOT NULL,
                    FOREIGN KEY(cliente_id_fk) REFERENCES Clientes(cliente_id),
                    FOREIGN KEY(sala_id_fk) REFERENCES Salas(sala_id)
                )
            """)
            
            if not db_ya_existe:
                print("Se inicia con un estado inicial vacio")
            else:
                print("Se encontro una version anterior del estado")
            
    except Error as e:
        print(f"Error de SQLite al inicializar: {e}")
        sys.exit(1)
    except Exception as e:
        print(f"Ocurrio un error inesperado: {e}")
        sys.exit(1)

def agregar_reservacion(conexion):
    print("\n--- 1. Registrar Nueva Reservacion ---")
    cursor = conexion.cursor()
    
    try:
        cursor.execute("SELECT cliente_id, nombre, apellidos FROM Clientes ORDER BY apellidos, nombre")
        lista_clientes = cursor.fetchall()
        if not lista_clientes:
            print("Error: No hay clientes registrados")
            return

        ids_validos = [c[0] for c in lista_clientes]
        
        id_cliente = None
        while True:
            print("Clientes Registrados:")
            tabla_clientes = pd.DataFrame(lista_clientes, columns=["ID", "Nombre", "Apellidos"])
            print(tabla_clientes.to_string(index=False))
        
            id_cliente_texto = input("Seleccione el ID del cliente (o 'C' para cancelar): ").strip()

            if id_cliente_texto.upper() == 'C':
                print("Operacion cancelada")
                return

            try:
                id_cliente_seleccionado = int(id_cliente_texto)
            except ValueError:
                print("\nError: El ID debe ser un numero. Intente de nuevo\n")
                continue 

            if id_cliente_seleccionado in ids_validos:
                id_cliente = id_cliente_seleccionado
                break
            else:
                print("\nError: ID de cliente no existe. Intente de nuevo\n")

        fecha_seleccionada = None
        while fecha_seleccionada is None:
            fecha_texto = input(f"Fecha de reserva ({formato_fecha}): ").strip()
            
            try:
                fecha_intento = datetime.datetime.strptime(fecha_texto, formato_fecha)
                
                fecha_limite = (datetime.datetime.today() + datetime.timedelta(days=2)).date()

                if fecha_intento.date() < fecha_limite:
                    print(f"Error: La fecha debe ser al menos 2 dias despues de hoy (minimo {fecha_limite.strftime(formato_fecha)})")
                    continue

                if fecha_intento.strftime('%w') == '0':
                    print("Error: No se puede reservar en Domingo")
                    
                    siguiente_lunes = fecha_intento + datetime.timedelta(days=1)
                    siguiente_lunes_texto = siguiente_lunes.strftime(formato_fecha)
                    
                    confirmacion = input(f"¿Desea reservar el Lunes siguiente ({siguiente_lunes_texto})? (S/N): ").strip().upper()
                    if confirmacion == 'S':
                        fecha_seleccionada = siguiente_lunes
                    else:
                        continue
                else:
                    fecha_seleccionada = fecha_intento

            except ValueError:
                print(f"Error: formato de fecha incorrecto, debe ser {formato_fecha}")

        print(f"\nBuscando salas disponibles para {fecha_seleccionada.strftime(formato_fecha)}...")
        
        consulta_ocupadas = """
            SELECT sala_id_fk, turno FROM Reservaciones
            WHERE DATE(fecha) = ? AND estado = 'Activa'
        """
        cursor.execute(consulta_ocupadas, (fecha_seleccionada.date(),))
        
        salas_ocupadas = set(cursor.fetchall()) 
        
        cursor.execute("SELECT sala_id, nombre, cupo FROM Salas")
        lista_salas = cursor.fetchall()
        
        salas_para_reporte = []
        turnos = ["Mañana", "Tarde", "Noche"]
        
        for sala_tupla in lista_salas:
            id_sala, nombre_sala, cupo_sala = sala_tupla
            turnos_disponibles = []
            for turno in turnos:
                if (id_sala, turno) not in salas_ocupadas:
                    turnos_disponibles.append(turno)
            
            if turnos_disponibles:
                salas_para_reporte.append([id_sala, nombre_sala, cupo_sala, ", ".join(turnos_disponibles)])

        if not salas_para_reporte:
            print("Error: No hay salas con turnos disponibles para esa fecha")
            return

        tabla_salas = pd.DataFrame(salas_para_reporte, columns=["ID", "Nombre", "Cupo", "Turnos Libres"])
        print(tabla_salas.to_string(index=False))

        id_sala_texto = input("Seleccione el ID de la sala: ").strip()
        id_sala_seleccionada = int(id_sala_texto)
        
        turno_seleccionado = input("Seleccione el Turno (Mañana, Tarde, Noche): ").strip().capitalize()
        if turno_seleccionado not in turnos:
            print("Error: Turno no valido. Debe ser Mañana, Tarde o Noche")
            return
            
        nombre_del_evento = input("Nombre del evento: ").strip()
        if not nombre_del_evento: 
            print("Error: El nombre del evento no puede estar vacio")
            return

        if (id_sala_seleccionada, turno_seleccionado) in salas_ocupadas:
            print("Error: Ese turno para esa sala ya no esta disponible")
            return

        sql_insert = """
            INSERT INTO Reservaciones (cliente_id_fk, sala_id_fk, nombre_evento, fecha, turno, estado)
            VALUES (?, ?, ?, ?, ?, 'Activa')
        """
        datos_para_insertar = (id_cliente, id_sala_seleccionada, nombre_del_evento, fecha_seleccionada, turno_seleccionado)
        cursor.execute(sql_insert, datos_para_insertar)
        
        conexion.commit()
        print(f"Reservacion registrada con exito. Folio: {cursor.lastrowid}")

    except ValueError:
        print("Error: El ID de la sala debe ser un numero")
    except Error as e:
        print(f"Error de Base de Datos: {e}")

def editar_nombre_evento(conexion):
    print("\n--- 2. Editar Nombre de Evento ---")
    cursor = conexion.cursor()
    
    try:
        inicio_texto = input(f"Fecha de inicio del rango ({formato_fecha}): ").strip()
        fin_texto = input(f"Fecha de fin del rango ({formato_fecha}): ").strip()
        
        fecha_inicio = datetime.datetime.strptime(inicio_texto, formato_fecha).date()
        fecha_fin = datetime.datetime.strptime(fin_texto, formato_fecha).date()
        
        consulta_sql = """
            SELECT reserva_id, nombre_evento, fecha FROM Reservaciones
            WHERE DATE(fecha) BETWEEN ? AND ? AND estado = 'Activa'
            ORDER BY fecha
        """
        cursor.execute(consulta_sql, (fecha_inicio, fecha_fin))
        lista_eventos = cursor.fetchall() 
        
        if not lista_eventos:
            print("No se encontraron eventos activos en ese rango de fechas")
            return
            
        print("\nEventos encontrados en el rango:")
        eventos_para_tabla = [
            (r[0], r[1], r[2].strftime(formato_fecha)) for r in lista_eventos
        ]
        tabla_eventos = pd.DataFrame(eventos_para_tabla, columns=["Folio", "Nombre Evento", "Fecha"])
        print(tabla_eventos.to_string(index=False))
        
        ids_validos = [r[0] for r in lista_eventos]
        
        while True:
            folio_texto = input("ID (Folio) del evento a modificar (o 'C' para cancelar): ").strip()
            if folio_texto.upper() == 'C':
                print("Operacion cancelada")
                return
            
            folio_seleccionado = int(folio_texto)
            
            if folio_seleccionado in ids_validos:
                nuevo_nombre_evento = input("Nuevo nombre del evento: ").strip()
                if not nuevo_nombre_evento: 
                    print("Error: El nombre no puede estar vacio. Intente de nuevo")
                    continue

                consulta_actualizar = "UPDATE Reservaciones SET nombre_evento = ? WHERE reserva_id = ?"
                cursor.execute(consulta_actualizar, (nuevo_nombre_evento, folio_seleccionado))
                conexion.commit()
                print("Nombre del evento actualizado con exito")
                break
            else:
                print("Error: Ese folio no pertenece al rango mostrado. Intente de nuevo")

    except ValueError:
        print(f"Error: Formato de fecha incorrecto ({formato_fecha}) o el folio no es un numero")
    except Error as e:
        print(f"Error de base de datos: {e}")

def consultar_y_exportar(conexion):
    print("\n--- 3. Consultar y Exportar Reservaciones por Fecha ---")
    
    fecha_consulta_texto = input(f"Ingresa la fecha a consultar ({formato_fecha}) (o Enter para hoy): ").strip()
    
    try:
        if not fecha_consulta_texto:
            fecha_consultada = datetime.date.today()
        else:
            fecha_consultada = datetime.datetime.strptime(fecha_consulta_texto, formato_fecha).date()
        
        cursor = conexion.cursor()
        
        consulta_sql = """
            SELECT R.reserva_id, C.nombre || ' ' || C.apellidos, S.nombre, S.cupo, R.turno, R.nombre_evento
            FROM Reservaciones R
            JOIN Clientes C ON R.cliente_id_fk = C.cliente_id
            JOIN Salas S ON R.sala_id_fk = S.sala_id
            WHERE DATE(R.fecha) = ? AND R.estado = 'Activa'
            ORDER BY R.turno
        """
        cursor.execute(consulta_sql, (fecha_consultada,))
        lista_registros = cursor.fetchall()
        
        if not lista_registros:
            print(f"No hay reservaciones activas para {fecha_consultada.strftime(formato_fecha)}")
            return

        nombres_columnas = ["Folio", "Cliente", "Sala", "Cupo", "Turno", "Evento"]
        tabla_reporte = pd.DataFrame(lista_registros, columns=nombres_columnas)
        print(f"\nReporte de Reservaciones para {fecha_consultada.strftime(formato_fecha)}")
        print(tabla_reporte.to_string(index=False))
        
        print("\n--- Opciones de Exportacion ---")
        opcion_exportar = input("¿Desea exportar este reporte? (CSV/JSON/EXCEL/N): ").strip().upper()
        
        if opcion_exportar == 'CSV':
            tabla_reporte.to_csv(f"reporte_{fecha_consultada}.csv", index=False)
            print("Reporte exportado a CSV")
            
        elif opcion_exportar == 'JSON':
            datos_para_json = [dict(zip(nombres_columnas, reg)) for reg in lista_registros]
            with open(f"reporte_{fecha_consultada}.json", "w") as archivo:
                json.dump(datos_para_json, archivo, indent=4)
            print("Reporte exportado a JSON")
            
        elif opcion_exportar == 'EXCEL':
            crear_archivo_excel(lista_registros, nombres_columnas, fecha_consultada)
            print("Reporte exportado a Excel con formato")
            
    except ValueError:
        print(f"Error: Formato de fecha incorrecto. Debe ser {formato_fecha}")
    except Error as e:
        print(f"Error al consultar: {e}")

def crear_archivo_excel(registros, columnas, fecha_obj):
    libro_excel = openpyxl.Workbook()
    hoja_excel = libro_excel.active
    hoja_excel.title = "Reservaciones"
    
    estilo_titulo = Font(bold=True, size=14)
    estilo_encabezado = Font(bold=True)
    estilo_borde = Border(bottom=Side(border_style="thick"))
    estilo_centrado = Alignment(horizontal="center", vertical="center")
    
    hoja_excel["A1"] = f"Reporte de Reservaciones - {fecha_obj.strftime(formato_fecha)}"
    hoja_excel["A1"].font = estilo_titulo
    
    for num_columna, nombre_columna in enumerate(columnas, start=1):
        celda_actual = hoja_excel.cell(row=3, column=num_columna, value=nombre_columna)
        celda_actual.font = estilo_encabezado
        celda_actual.border = estilo_borde
        celda_actual.alignment = estilo_centrado
        
    for num_fila, registro in enumerate(registros, start=4):
        for num_columna, valor in enumerate(registro, start=1):
            celda_actual = hoja_excel.cell(row=num_fila, column=num_columna, value=valor)
            celda_actual.alignment = estilo_centrado
            
    libro_excel.save(f"reporte_{fecha_obj}.xlsx")

def cancelar_una_reservacion(conexion):
    print("\n--- 4. Cancelar Reservacion ---")
    cursor = conexion.cursor()
    
    try:
        inicio_texto = input(f"Fecha de inicio del rango ({formato_fecha}): ").strip()
        fin_texto = input(f"Fecha de fin del rango ({formato_fecha}): ").strip()
        
        fecha_inicio = datetime.datetime.strptime(inicio_texto, formato_fecha).date()
        fecha_fin = datetime.datetime.strptime(fin_texto, formato_fecha).date()
        
        consulta_sql = """
            SELECT reserva_id, nombre_evento, fecha FROM Reservaciones
            WHERE DATE(fecha) BETWEEN ? AND ? AND estado = 'Activa'
            ORDER BY fecha
        """
        cursor.execute(consulta_sql, (fecha_inicio, fecha_fin))
        lista_eventos = cursor.fetchall()
        
        if not lista_eventos:
            print("No se encontraron eventos activos en ese rango de fechas")
            return
            
        print("\nEventos encontrados en el rango:")
        eventos_para_tabla = [
            (r[0], r[1], r[2].strftime(formato_fecha)) for r in lista_eventos
        ]
        tabla_eventos = pd.DataFrame(eventos_para_tabla, columns=["Folio", "Nombre Evento", "Fecha"])
        print(tabla_eventos.to_string(index=False))
        
        eventos_validos_dict = {r[0]: r[2] for r in lista_eventos} 
        
        folio_texto = input("ID (Folio) del evento a CANCELAR: ").strip()
        folio_seleccionado = int(folio_texto)
        
        if folio_seleccionado not in eventos_validos_dict:
            print("Error: Ese Folio no pertenece al rango mostrado")
            return
            
        fecha_de_la_reserva = eventos_validos_dict[folio_seleccionado]
        fecha_limite_cancelacion = (datetime.datetime.today() + datetime.timedelta(days=2)).date()

        if fecha_de_la_reserva.date() <= fecha_limite_cancelacion:
            print("Error: Cancelacion rechazada. Debe ser con al menos 2 dias de anticipacion")
            return
            
        confirmacion = input(f"¿Seguro que desea cancelar el Folio {folio_seleccionado}? (S/N): ").strip().upper()
        
        if confirmacion == 'S':
            consulta_actualizar = "UPDATE Reservaciones SET estado = 'Cancelada' WHERE reserva_id = ?"
            cursor.execute(consulta_actualizar, (folio_seleccionado,))
            conexion.commit()
            print("Reservacion cancelada con exito")
        else:
            print("Operacion cancelada")

    except ValueError:
        print(f"Error: Formato de fecha incorrecto ({formato_fecha}) o el Folio no es un numero")
    except Error as e:
        print(f"Error de Base de Datos: {e}")

def agregar_cliente(conexion):
    print("\n--- 5. Registrar Nuevo Cliente ---")
    nombre = input("Nombre del cliente: ").strip()
    apellidos = input("Apellidos del cliente: ").strip()

    if not nombre or not apellidos:
        print("Error: El nombre y el apellido no pueden estar vacios")
        return

    try:
        cursor = conexion.cursor()
        sql = "INSERT INTO Clientes (nombre, apellidos) VALUES (?, ?)"
        datos = (nombre, apellidos)
        cursor.execute(sql, datos)
        conexion.commit()
        print(f"Cliente registrado. Folio: {cursor.lastrowid}")
        
    except Error as e:
        print(f"Error al registrar cliente: {e}")

def agregar_sala(conexion):
    print("\n--- 6. Registrar Nueva Sala ---")
    nombre = input("Nombre de la sala: ").strip()
    
    if not nombre:
        print("Error: El nombre de la sala no puede estar vacio")
        return
        
    try:
        cupo = int(input("Cupo de la sala: ").strip())
        if cupo <= 0:
            raise ValueError("El cupo debe ser un numero entero mayor a cero")
            
        cursor = conexion.cursor()
        sql = "INSERT INTO Salas (nombre, cupo) VALUES (?, ?)"
        datos = (nombre, cupo)
        cursor.execute(sql, datos)
        conexion.commit()
        print(f"Sala registrada. Folio: {cursor.lastrowid}")
        
    except ValueError as e:
        print(f"Error en el cupo: {e}")
    except Error as e:
        print(f"Error al registrar sala: {e}")

def confirmar_salida():
    confirmacion = input("¿Esta seguro que desea salir del sistema? (S/N): ").strip().upper()
    if confirmacion == 'S':
        print("Saliendo del sistema")
        return True
    else:
        print("Operacion cancelada. Regresando al menu")
        return False

def programa_principal():
    
    preparar_db()
    
    try:
        with sqlite3.connect(archivo_db, 
                             detect_types=sqlite3.PARSE_DECLTYPES | sqlite3.PARSE_COLNAMES) as conexion:
            
            conexion.execute("PRAGMA foreign_keys = 1")

            while True:
                print("\n--- Menu Principal: Sistema de Reservas ---")
                print("1. Registrar Reservacion")
                print("2. Editar Nombre de Evento")
                print("3. Consultar y Exportar Reservaciones por Fecha")
                print("4. Cancelar Reservacion")
                print("5. Registrar Nuevo Cliente")
                print("6. Registrar Nueva Sala")
                print("7. Salir")
                
                opcion = input("Elige una opcion: ").strip()
                
                if opcion == '1':
                    agregar_reservacion(conexion)
                elif opcion == '2':
                    editar_nombre_evento(conexion)
                elif opcion == '3':
                    consultar_y_exportar(conexion)
                elif opcion == '4':
                    cancelar_una_reservacion(conexion)
                elif opcion == '5': 
                    agregar_cliente(conexion)
                elif opcion == '6': 
                    agregar_sala(conexion)
                elif opcion == '7':
                    if confirmar_salida():
                        break
                else:
                    print("Error: Opcion no valida")

    except Error as e:
        print(f"Error fatal: no se pudo conectar a la base de datos: {e}")
        sys.exit(1)

programa_principal()