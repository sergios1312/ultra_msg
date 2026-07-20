# Generador Aleatorio de Mensajes desde Excel

Este es un script simple en Python diseñado para leer nombres desde una columna en una tabla de Excel, generar un mensaje de saludo personalizado (`Hola [nombre]! te saluda Giantmarco García de DJI Agriculture - Grupo QTC! Le escribía por su interés en el curso de drones agrícolas!`) y registrar cada mensaje con su respectiva fecha y hora de generación.

## Características

1. **Lectura Automática de Excel**: Lee los nombres directamente desde la primera columna de un archivo Excel llamado `contactos.xlsx`.
2. **Generación Automatizada y Auto-creación**: Si el archivo Excel `contactos.xlsx` no existe al iniciar, el script creará uno automáticamente con nombres de ejemplo (`Juan`, `María`, `Carlos`, etc.) para que puedas probarlo al instante.
3. **Frecuencia Controlada y Aleatoria**:
   - Envía exactamente **10 mensajes por hora** (promedio de 1 cada 6 minutos).
   - Divide la hora en 10 intervalos de 6 minutos (360 segundos). En cada intervalo, selecciona un segundo de forma completamente aleatoria para generar el mensaje y registrarlo.
   - Esto asegura un comportamiento aleatorio sin riesgo de enviar ráfagas seguidas ni de pasar largos periodos en silencio.
4. **Registro de Log**: Registra cada envío en un archivo llamado `registro_mensajes.log` con la fecha, la hora exacta, el número correlativo del mensaje y el texto generado.
5. **Detección Dinámica**: Vuelve a cargar el archivo Excel en cada ciclo. Si añades o eliminas nombres de la columna mientras el script está ejecutándose, se tomarán en cuenta en el siguiente ciclo sin necesidad de reiniciar el script.

---

## Requisitos

El script solo necesita la librería `openpyxl` para manejar archivos Excel.

Si ejecutas el script en otra computadora, puedes instalar la dependencia ejecutando:

```bash
pip install openpyxl
```

---

## Cómo Ejecutar el Script

1. Abre una terminal o consola de comandos (PowerShell / CMD) en esta carpeta.
2. Ejecuta el script con:

   ```bash
   python generar_mensajes.py
   ```

3. El script creará `contactos.xlsx` (si no existe) y comenzará su ejecución.
4. Para detener el script, simplemente presiona `Ctrl + C` en tu teclado.

---

## Cómo Probarlo Rápidamente (Modo Prueba)

Esperar 6 minutos por cada mensaje durante las pruebas puede ser lento. Por eso, el script cuenta con un **Modo Prueba**:

1. Abre el archivo [generar_mensajes.py](file:///d:/proyectos/ultra_msg/generar_mensajes.py).
2. En la sección de configuración (línea 13), cambia `MODO_PRUEBA = False` a `MODO_PRUEBA = True`:
   ```python
   MODO_PRUEBA = True
   ```
3. Ejecuta de nuevo el script. Los mensajes se generarán de forma aleatoria en intervalos de **10 segundos** en lugar de 6 minutos, permitiéndote comprobar el funcionamiento del log y la selección aleatoria de inmediato.
4. Una vez verificado, vuelve a poner `MODO_PRUEBA = False` para su uso normal.

---

## Archivos Generados

* **`contactos.xlsx`**: Archivo Excel que contiene la lista de nombres. Puedes editarlo con Excel para añadir tus propios nombres en la primera columna (columna A). El script ignora la primera fila si tiene títulos como "Nombre" o "Nombres".
* **`registro_mensajes.log`**: Archivo de texto plano que se va completando con las ejecuciones. Cada línea tiene el siguiente formato:
  ```text
  [2026-06-02 15:55:00] Mensaje #001 | Mensaje: "Hola Juan! te saluda Giantmarco García de DJI Agriculture - Grupo QTC! Le escribía por su interés en el curso de drones agrícolas!"
  [2026-06-02 16:00:24] Mensaje #002 | Mensaje: "Hola María! te saluda Giantmarco García de DJI Agriculture - Grupo QTC! Le escribía por su interés en el curso de drones agrícolas!"
  ```

---

## 🧠 Habilidades Técnicas & Aprendizaje

* **Estrategias Anti-Spam de Envío Programado**: Algoritmo para aleatorizar los intervalos de tiempo en segundos dentro de bloques fijos de tiempo para evitar ser penalizado por las plataformas de mensajería (WhatsApp / UltraMsg API).
* **Persistencia Robusta de Archivos**: Mecanismos de reintento y políticas de retardo para manejar colisiones de bloqueo si el archivo Excel de contactos se encuentra abierto por un usuario de forma simultánea.
* **Manejo Dinámico de Entradas**: Algoritmo que recarga el catálogo en cada iteración del bucle, permitiendo actualizar la lista de contactos en caliente sin necesidad de detener o reiniciar el script de Python.
