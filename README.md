<<<<<<< HEAD
# Automatizador de Prospectos de Empresas - Colombia

Este script de automatización en Python está diseñado para completar de forma inteligente una lista de empresas en Excel (`prospecto_empresas_Bogota.xlsx`), buscando en Internet sus teléfonos conmutadores/celulares y contactos clave de LinkedIn (CEO, Gerentes, Directores, TI, etc.).

## Características Principales
1. **Navegación Visible (Anti-Bloqueo)**: Abre un navegador visible (Chromium) para simular navegación humana. Si Google o DuckDuckGo presentan un CAPTCHA, el script se detiene y espera a que lo resuelvas con el mouse/teclado en la ventana del navegador. Una vez resuelto, se reanuda de inmediato.
2. **Extracción Inteligente de Teléfonos**: Usa expresiones regulares calibradas para identificar y limpiar números fijos (conmutadores de Bogotá con prefijo `601`) y celulares de Colombia (prefijo `3`).
3. **Identificación de Contactos**: Busca perfiles públicos de LinkedIn indexados de cargos altos de la empresa (CEO, Gerente, Director, Fundador, Ventas, Sistemas). Extrae nombres, cargos aproximados y URLs públicas de hasta 2 contactos por empresa sin necesidad de iniciar sesión en LinkedIn (para proteger tu cuenta).
4. **Carga y Guardado Seguro**:
   - Preserva todos los formatos, fórmulas, anchos de columna y pestañas secundarias (como `Leyenda`).
   - Guarda el progreso automáticamente tras procesar cada empresa. Si detienes el script, se queda guardado todo lo avanzado.
   - Detecta si el archivo Excel está abierto por Microsoft Excel y pide al usuario cerrarlo antes de guardar, evitando que se pierda la información.
5. **Reanudación Incremental**: Ignora automáticamente las empresas marcadas como "Procesado" o "No encontrado". Puedes ejecutar el script por lotes (ej: 10 hoy, 50 mañana) y continuará justo donde lo dejaste.

## Requisitos y Preparación

1. **Instalar Dependencias de Python**:
   Asegúrate de tener instaladas las bibliotecas de automatización ejecutando en tu terminal de PowerShell:
   ```powershell
   pip install playwright openpyxl pandas
   ```

2. **Instalar Navegadores de Playwright**:
   Ejecuta el siguiente comando para que Playwright descargue su navegador Chromium:
   ```powershell
   playwright install chromium
   ```

## Cómo Usar el Script

1. Cierra el archivo `prospecto_empresas_Bogota.xlsx` si lo tienes abierto en Excel.
2. Abre la terminal de PowerShell en la carpeta donde está el script y ejecútalo:
   ```powershell
   python run_automation.py
   ```
3. El script mostrará las estadísticas actuales (cuántas empresas hay en total, cuántas ya se procesaron y cuántas quedan pendientes).
4. **Configura la Ejecución**:
   - Ingresa el número de empresas a procesar en esta tanda (o presiona ENTER para procesarlas todas).
   - Selecciona el motor de búsqueda escribiendo `1` (Google, recomendado) o `2` (DuckDuckGo).
5. Se abrirá la ventana del navegador y comenzará a realizar las búsquedas.
6. **Resolución de CAPTCHAs**:
   - Si en algún momento la búsqueda se bloquea y aparece un CAPTCHA en el navegador, el script pitará y te mostrará un mensaje en la terminal indicándote que lo resuelvas.
   - Resuelve el CAPTCHA en el navegador visible y, una vez que la página vuelva a mostrar los resultados de búsqueda normales, el script continuará procesando por sí solo. No necesitas tocar la consola.
7. Al finalizar la tanda seleccionada, el navegador se cerrará automáticamente y podrás abrir tu archivo Excel para ver los nuevos datos actualizados.
=======
# AutomatizacionConsultaWeb
>>>>>>> a0927be112bfd9e1efb12029cc1d614bacdff3cd
