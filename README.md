# RemesaPro

[Guía de inicio y revisión de pagos](INICIO.md) · [English](#english)

Aplicación de escritorio de CIEE para revisar informes de gastos, comprobar las cuentas de los proveedores y preparar remesas de transferencias SEPA. El análisis se ejecuta localmente. La autorización del pago corresponde al banco.

## Flujo de trabajo

1. **Revisar cuentas** abre la primera hoja del Excel de proveedores en modo de lectura. Se requieren las columnas `NOMBRE` e `IBAN`. `CONCEPTO_NORMA` es opcional. Se pueden crear una plantilla vacía y una copia de las tres columnas de trabajo sin repeticiones idénticas.
2. **Analizar archivos** lee los PDF de Informe de Gastos en español e inglés. La asignación automática exige una coincidencia de nombre con una sola cuenta, sin otros titulares ni conceptos contradictorios. Las coincidencias parciales requieren elegir el proveedor. En [la guía](INICIO.md) se describen las reglas y los atajos.
3. **Gastos** y **Peticiones** separan los reembolsos de las solicitudes de fondos. Las peticiones se consultan en su propia vista y hoja de Excel. Están excluidas de SEPA.
4. **Incidencias** explica los problemas de cada pago. **Duplicados** detecta transferencias de igual importe a la misma cuenta en la remesa actual. Cada fila confirmada se incluye por separado.
5. **En SEPA** muestra el conjunto de transferencias que cuenta para el total. La búsqueda y los filtros solo modifican la vista. Comprueba el detalle en **Vista previa XML** antes de generar la remesa.

| Caso | Tratamiento |
| --- | --- |
| Transferencia en euros con saldo positivo y cuenta validada | Se incluye el saldo a reembolsar. |
| Provisión de fondos | Se comprueba que los gastos menos la provisión coincidan con el saldo firmado del resumen. |
| Devolución, saldo cero, otra divisa, tarjeta, efectivo, factura pendiente o resumen incoherente | Se excluye del pago. |
| PDF antiguo, Excel de gastos anterior o forma de pago sin identificar | Se exige confirmar el documento, la divisa y la transferencia. |
| Nombre parecido, cuenta compartida o varias opciones | Se pide una elección o una verificación expresa. |
| Cuenta modificada después de analizar | Se interrumpe la salida y se muestran los pagos que requieren una nueva revisión. |

El XML sigue el formato `pain.001.001.03`. Comprueba la compatibilidad con el banco. Un IBAN que pasa el control de formato, longitud, módulo 97 y, para España, CCC, puede pertenecer a otra persona.

## Uso local

Descomprime el paquete en una carpeta privada con permiso de escritura. Se recomienda Python 3.13 con Tkinter. La aplicación también se ha probado con Python 3.12. Los archivos `Iniciar-RemesaPro.cmd` para Windows e `Iniciar-RemesaPro.command` para macOS y Linux preparan un entorno local para las dependencias.

Si ya trabajas dentro de un entorno virtual, puedes instalar los paquetes y arrancar desde aquí.

```sh
python -m pip install -r requirements.txt
python process_remesa.py
```

Para usar las versiones publicadas, consulta [GitHub Releases](https://github.com/aruizciee/RemesaPro/releases). Las mejoras de una rama local solo están disponibles en esa rama hasta que se publique otra compilación.

### Archivos de trabajo

| Archivo | Función |
| --- | --- |
| `Base datos IBAN proveedores.xlsx` o el XLSX seleccionado | Directorio de proveedores. Los números de fila del diagnóstico se refieren a la primera hoja. |
| `FA25_REMESA PAGOS SANTANDER_.xlsx` | Plantilla opcional de encabezados de salida. Requiere `NOMBRE`, `IBAN` e `IMPORTE`. |
| `remesa_config.json` | Rutas, concepto por defecto y datos del ordenante definidos en Configuración. |
| `remesa_session.json` | Último análisis, decisiones de revisión y ediciones locales. |
| `REMESA_GENERADA_*.xlsx` | Libro de trabajo con las hojas Remesa, Revisión y Peticiones según los documentos disponibles. |
| `REMESA_SEPA_*.xml` | Transferencias incluidas. |

Las rutas, los datos bancarios y la sesión pueden quedar en claro en la carpeta de ejecución. Restringe el acceso. Conserva una copia de seguridad antes de modificar el directorio desde la aplicación.

## Desarrollo y pruebas

- `informes_gastos.py` lee la cabecera, el resumen y las continuaciones de tabla. Comprueba la divisa, el sentido del saldo y la forma de pago.
- `cuentas.py` lee y revisa el Excel, valida IBAN, localiza cuentas compartidas y crea plantillas o copias. Las actualizaciones explícitas del directorio comprueban los valores previos antes de sustituir el archivo.
- `process_remesa.py` reúne la interfaz en Tkinter, el análisis de la carpeta, la revisión de pagos y la generación de Excel y XML.

```sh
python -m unittest -v
```

Las pruebas generan PDF y libros de Excel sintéticos en directorios temporales. Las de Tkinter necesitan una pantalla y se omiten cuando no está disponible. Antes de distribuir una compilación, comprueba los resultados en el sistema de destino.

### Compilación

En Windows, desde un entorno con los requisitos instalados, ejecuta los siguientes comandos.

```sh
python -m pip install pyinstaller
python -m PyInstaller RemesaPro.spec
```

El flujo de compilación del repositorio prepara el ejecutable de Windows y la aplicación para macOS. El paso de publicación crea una versión en GitHub. Consulta `.github/workflows/build-exe.yml` antes de ejecutarlo.

## English

RemesaPro is a local CIEE desktop application for checking expense reports and supplier accounts and preparing SEPA credit transfer files. The Spanish [quick guide](INICIO.md) covers setup, controls, review steps and keyboard shortcuts.

- The first sheet of the supplier workbook must contain `NOMBRE` and `IBAN`. The default payment description in `CONCEPTO_NORMA` is optional. **Revisar cuentas** flags invalid accounts, conflicting names, multiple accounts and repeated entries. The optional clean copy keeps the three operational fields and a guide. Other sheets and columns remain in the original.
- Only positive reimbursements by bank transfer in euros are automatically eligible. Advances reduce the amount due. The reader distinguishes refunds to the company from reimbursements to the claimant. Older PDFs, legacy spreadsheets and unknown methods require manual checks.
- **Peticiones** displays fund requests separately. They appear in their own Excel sheet and never become SEPA transfers. **Duplicados** flags matching account and amount pairs within this batch.
- Ambiguous accounts and approximate names require explicit resolution. Verify ownership independently. The application rechecks the supplier workbook before saving payments. The bank determines whether a `pain.001.001.03` file meets its requirements.
- Run the commands under **Uso local** with Python 3.13 and Tkinter in a virtual environment. Local JSON, Excel and XML files can contain bank details in plain text. Keep them private.

## License / Licencia

This project is proprietary software developed for CIEE internal use.

Este proyecto es software propietario desarrollado para uso interno de CIEE.
