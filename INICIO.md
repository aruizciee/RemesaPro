# RemesaPro · Guía rápida

Este paquete contiene la versión de escritorio en código fuente. Descomprime el ZIP en una carpeta nueva y con permiso de escritura. Puedes probar la interfaz sin cargar información real.

## Abrir la aplicación

Usa Python 3.13 con Tkinter. Desde la carpeta descomprimida, abre una terminal y ejecuta estos comandos una vez para preparar el entorno y abrir la aplicación.

**Windows (PowerShell)**

```powershell
py -3.13 -m venv .venv
.\.venv\Scripts\python.exe -m pip install pandas pypdf openpyxl
.\.venv\Scripts\python.exe process_remesa.py
```

**macOS o Linux**

```sh
python3.13 -m venv .venv
.venv/bin/python -m pip install pandas pypdf openpyxl
.venv/bin/python process_remesa.py
```

En los siguientes arranques basta con el último comando de tu plataforma. En Linux puede hacer falta instalar el paquete de Tkinter de la distribución. Las actualizaciones automáticas solo se aplican al ejecutable instalado.

## Preparar y revisar una remesa

1. Elige la carpeta de notas PDF y XLSX y la base de proveedores. La primera hoja del Excel necesita las columnas `NOMBRE` e `IBAN`. La columna `CONCEPTO_NORMA` es opcional.
2. Pulsa **Analizar archivos**. Si cancelas, la carpeta está vacía o falla la carga, se conserva la remesa anterior. La cancelación espera a que acabe la lectura del archivo en curso.
3. Revisa **Incidencias**. Haz doble clic en Archivo o Estado para abrir el detalle o resolver una coincidencia. Puedes editar directamente el nombre, IBAN, importe y concepto. Al cambiar a un nombre desconocido en la tabla se borra la cuenta anterior para evitar pagar a otra persona.
4. Comprueba **Duplicados**. El contador indica filas con el mismo IBAN e importe. Esas filas también están en **En SEPA** y se pagan por separado si confirmas. Puedes quitarlas con Supr. El archivo original se conserva.
5. Comprueba el total y la fecha. **Configuración** permite guardar los datos del ordenante. En **Vista previa XML**, revisa las transferencias y abre la pestaña Código XML si necesitas inspeccionar los campos técnicos.
6. **Guardar Excel** incluye todas las filas, también las incidencias. **Generar SEPA XML** incluye solo los pagos válidos. Los filtros y la búsqueda no restringen la exportación. Los archivos se guardan en la carpeta de ejecución y se muestra la ruta completa.

**Deshacer** o Ctrl+Z con el foco en la tabla recupera el último cambio local. No revierte archivos exportados ni escrituras en la base de proveedores. Ctrl+F lleva al buscador. Esc en el buscador limpia la búsqueda y el filtro.

## Antes de usar datos reales

- Prueba primero con una copia del Excel de proveedores. Conserva una copia de seguridad, especialmente si tiene características avanzadas de Excel como macros, objetos o firmas.
- La sesión, la configuración, los Excel y los XML pueden contener datos bancarios en claro. Guárdalos en una carpeta privada y no los compartas.
- La aplicación genera archivos locales. No envía pagos. Verifica los importes, las cuentas, el número de transferencias y la fecha en el banco antes de autorizar una remesa. La aceptación del formato `pain.001.001.03` y los requisitos adicionales dependen del banco.

## Pruebas

Con el entorno preparado, ejecuta `python -m unittest -v` usando el intérprete de ese entorno. Las pruebas gráficas requieren una pantalla y se omiten cuando no está disponible. Las pruebas usan datos ficticios y directorios temporales.
