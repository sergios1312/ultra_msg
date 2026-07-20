import os
import sys
import time
import random
import datetime
import openpyxl
import requests

# --- CONFIGURACIÓN ---
EXCEL_FILE = "contactos_academy.xlsx"
LOG_FILE = "registro_mensajes.log"
# Por defecto, 6 minutos (360 segundos) para enviar 10 mensajes por hora.
# Cambia MODO_PRUEBA a True (intervalos de 10 segundos) si quieres hacer pruebas rápidas.
MODO_PRUEBA = False
INTERVALO_SEGUNDOS = 10 if MODO_PRUEBA else 360

# --- CONFIGURACIÓN DE ULTRAMSG ---
INSTANCE_ID = "instance179052"
TOKEN = "9exqn3bz5qqkgl3f"

def inicializar_excel():
    """Verifica que el archivo exista e inicializa la cabecera del código de envío si es necesario."""
    if not os.path.exists(EXCEL_FILE):
        print(f"[!] Error: No se encontró el archivo '{EXCEL_FILE}' en la carpeta.")
        print("[!] Por favor, asegúrate de que el archivo contactos_academy.xlsx esté en el directorio de trabajo.")
        sys.exit(1)
        
    while True:
        try:
            # Abrimos para verificar y preparar la cabecera
            wb = openpyxl.load_workbook(EXCEL_FILE)
            ws = wb.active
            
            # Escribimos cabecera en la columna C si está vacía
            cabecera_c = ws.cell(row=1, column=3).value
            if cabecera_c is None or str(cabecera_c).strip() == "":
                ws.cell(row=1, column=3, value="Codigo Envio")
                wb.save(EXCEL_FILE)
                print("[+] Inicializada cabecera 'Codigo Envio' en la columna C de Excel.")
            wb.close()
            break
        except PermissionError:
            print(f"[!] ADVERTENCIA: El archivo '{EXCEL_FILE}' está abierto en Excel y no se puede inicializar.")
            print("[!] Por favor, CIERRA el archivo Excel para poder continuar. Reintentando en 8 segundos...")
            time.sleep(8)
        except Exception as e:
            print(f"[!] Error al inicializar Excel: {e}")
            sys.exit(1)

def obtener_siguiente_contacto():
    """
    Busca en el Excel el primer contacto (fila) que no tenga código de envío en la columna C.
    Retorna (fila, nombre, telefono) o (None, None, None) si ya se procesaron todos.
    """
    try:
        wb = openpyxl.load_workbook(EXCEL_FILE, read_only=True)
        ws = wb.active
        
        # Empezamos desde la fila 2 (omitimos cabecera)
        for row_idx in range(2, ws.max_row + 1):
            nombre = ws.cell(row=row_idx, column=1).value
            telefono = ws.cell(row=row_idx, column=2).value
            codigo_envio = ws.cell(row=row_idx, column=3).value
            
            # Si hay un nombre pero la columna C está vacía, este es el siguiente a procesar
            if nombre and (codigo_envio is None or str(codigo_envio).strip() == ""):
                wb.close()
                nombre_str = str(nombre).strip()
                telefono_str = str(telefono).strip() if telefono is not None else ""
                return row_idx, nombre_str, telefono_str
                
        wb.close()
        return None, None, None
    except Exception as e:
        print(f"[!] Error al leer el siguiente contacto: {e}")
        return None, None, None

def marcar_como_enviado(fila, codigo):
    """
    Escribe el código de envío en la columna C para la fila indicada y guarda el Excel.
    Reintenta en caso de que el archivo esté bloqueado/abierto.
    """
    while True:
        try:
            wb = openpyxl.load_workbook(EXCEL_FILE)
            ws = wb.active
            ws.cell(row=fila, column=3, value=codigo)
            wb.save(EXCEL_FILE)
            wb.close()
            return True
        except PermissionError:
            print(f"[!] ADVERTENCIA: No se pudo guardar en '{EXCEL_FILE}' porque está abierto en Excel.")
            print("[!] Por favor, CIERRA el archivo Excel. Reintentando guardar en 8 segundos...")
            time.sleep(8)
        except Exception as e:
            print(f"[!] Error crítico al guardar el estado en Excel: {e}")
            return False

def enviar_mensaje_ultramsg(telefono, mensaje):
    """Realiza la petición POST a UltraMsg para enviar el mensaje por WhatsApp."""
    url = f"https://api.ultramsg.com/{INSTANCE_ID}/messages/chat"
    params = {
        "token": TOKEN,
        "to": telefono,
        "body": mensaje
    }
    
    try:
        r = requests.post(url, data=params, timeout=15)
        response_json = r.json()
        return response_json
    except Exception as e:
        return {"error": f"Excepción HTTP: {str(e)}"}

def registrar_en_log(numero_mensaje, codigo, nombre, telefono, mensaje, api_response):
    """Guarda en el archivo de registro la fecha, hora, código de envío, nombre y mensaje generado."""
    ahora = datetime.datetime.now()
    fecha_hora_str = ahora.strftime("%Y-%m-%d %H:%M:%S")
    linea_log = (
        f"[{fecha_hora_str}] Mensaje #{numero_mensaje:03d} | Código: {codigo} | "
        f"Destinatario: {nombre} ({telefono}) | Respuesta API: {api_response} | "
        f"Mensaje: \"{mensaje}\"\n"
    )
    
    try:
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(linea_log)
        # Imprimir en consola de forma desglosada
        print(f"[LOG] {linea_log.strip()}")
    except Exception as e:
        print(f"[!] Error al escribir en el log: {e}")

def main():
    print("=" * 80)
    print("      SCRIPT DE ENVÍO CON ULTRAMSG Y CONTROL DE DUPLICADOS (QTC)")
    print("=" * 80)
    print(f"Archivo Excel de origen: {EXCEL_FILE}")
    print(f"Archivo de registro (log): {LOG_FILE}")
    
    if MODO_PRUEBA:
        print("[!] ATENCIÓN: Modo prueba ACTIVO. Mensajes cada 10 segundos aprox.")
    else:
        print("[*] Modo normal: 10 mensajes por hora (un promedio de 1 cada 6 minutos).")
    print("Presiona Ctrl+C en cualquier momento para detener el script.\n")
    
    # Inicializamos el archivo Excel (crea la cabecera si falta)
    inicializar_excel()
    
    contador_mensajes = 0
    
    try:
        while True:
            # Medimos el inicio del intervalo para mantener precisión en el tiempo
            t_inicio = time.time()
            
            # 1. Buscar el siguiente contacto sin enviar
            fila, nombre, telefono = obtener_siguiente_contacto()
            
            if fila is None:
                print("\n[+] ¡Procesamiento completo! Todos los contactos en el archivo Excel ya tienen código de envío.")
                break
                
            contacto_id = fila - 1
            codigo_unico = f"QTC-{contacto_id:04d}"
            
            # Validar si el teléfono está vacío
            if not telefono or telefono.strip() == "":
                print(f"[!] ADVERTENCIA: El contacto '{nombre}' en la fila {fila} no tiene teléfono. Se marcará con error.")
                marcar_como_enviado(fila, "ERROR_SIN_TEL")
                continue
                
            # 2. Generar el retraso aleatorio para este intervalo de 6 minutos (o 10s en modo prueba)
            retraso_aleatorio = random.uniform(0, INTERVALO_SEGUNDOS)
            
            ahora_str = datetime.datetime.now().strftime("%H:%M:%S")
            siguiente_envio = datetime.datetime.now() + datetime.timedelta(seconds=retraso_aleatorio)
            print(f"[{ahora_str}] Siguiente contacto: Fila {fila} - {nombre} ({telefono}) | Código: {codigo_unico}")
            print(f"[{ahora_str}] Esperando momento aleatorio para enviar (aprox. a las {siguiente_envio.strftime('%H:%M:%S')})...")
            
            # 3. Esperar hasta el momento elegido
            time.sleep(retraso_aleatorio)
            
            # 4. Generar mensaje
            mensaje = f"Hola {nombre}! te saluda Giantmarco García de DJI Agriculture - Grupo QTC! Le escribía por su interés en el curso de drones agrícolas!"
            
            # 5. Enviar mensaje a través de UltraMsg
            print(f"[*] Enviando mensaje a {nombre} ({telefono})...")
            api_response = enviar_mensaje_ultramsg(telefono, mensaje)
            
            # Imprimimos la respuesta en la consola del log tal como solicitó el usuario
            print("[RESULTADO API]:", api_response)
            
            # 6. Marcar como enviado en el archivo Excel escribiendo el código
            contador_mensajes += 1
            if marcar_como_enviado(fila, codigo_unico):
                # 7. Registrar en el log si se guardó correctamente en el Excel
                registrar_en_log(contador_mensajes, codigo_unico, nombre, telefono, mensaje, api_response)
            else:
                print(f"[!] No se pudo registrar el envío del contacto {nombre} en el Excel. Se omitirá en este ciclo.")
            
            # 8. Esperar el resto del intervalo para completar el ciclo de tiempo exacto
            t_transcurrido = time.time() - t_inicio
            t_restante = INTERVALO_SEGUNDOS - t_transcurrido
            if t_restante > 0:
                time.sleep(t_restante)
                
    except KeyboardInterrupt:
        print("\n[+] Script detenido por el usuario. ¡Hasta luego!")
    except Exception as e:
        print(f"\n[!] Ocurrió un error inesperado en el bucle principal: {e}")

if __name__ == "__main__":
    main()
