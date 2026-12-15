# RemesaPro · Guía rápida

## Abrir la edición local

Descomprime el ZIP en una carpeta nueva, privada y con permiso de escritura. Usa Python 3.13 con Tkinter. También se ha probado el código con Python 3.12.

- **Windows**. Abre `Iniciar-RemesaPro.cmd` con doble clic.
- **macOS**. Abre `Iniciar-RemesaPro.command`. Si el sistema impide abrir el archivo, usa los comandos manuales del final.
- **Linux**. Ejecuta `sh Iniciar-RemesaPro.command` desde una terminal. Algunas distribuciones requieren instalar Tkinter y el módulo venv por separado.

El primer arranque prepara un entorno aislado en `.venv` y descarga las dependencias de Python. Necesita conexión a Internet para instalarlas. El análisis de informes y la preparación de la remesa se hacen en el equipo.

## 1. Comprobar tu Excel de cuentas

Conserva una copia de seguridad. Puedes revisar tu libro sin cargar gastos. Abre **Revisar cuentas** y pulsa **Elegir Excel**. Si prefieres empezar con un libro vacío, usa **Crear plantilla** o el Excel en blanco incluido en la descarga.

La aplicación lee la **primera hoja** del archivo XLSX. Escribe los encabezados en la fila 1 y los datos desde la fila 2, sin fórmulas en estas columnas.

| Columna | Qué escribir |
| --- | --- |
| `NOMBRE` | Nombre completo que figura en el informe. |
| `IBAN` | IBAN completo en formato texto. Se admiten espacios, guiones y puntos. |
| `CONCEPTO_NORMA` | Opcional. Concepto habitual del proveedor, hasta 140 caracteres. |

La plantilla señala en ámbar los textos repetidos y en rojo las celdas obligatorias que faltan en una fila con datos. Los avisos de Excel abarcan las primeras 10.000 filas de datos. **Revisar cuentas** comprueba la hoja completa, normaliza los IBAN y conserva la numeración original de las filas.

Activa **Solo incidencias**. Busca por nombre, número de fila o últimos cuatro caracteres del IBAN. Selecciona una fila para leer el detalle completo. Después de corregir el Excel y guardarlo, pulsa **Volver a revisar**.

**Guardar incidencias** crea un libro nuevo con todos los avisos y errores del último diagnóstico, aunque hayas usado el buscador. Incluye nombres, números de fila, el final de cada IBAN y los motivos. El informe conserva información personal, así que guárdalo en una carpeta privada.

| Situación | Qué hace RemesaPro |
| --- | --- |
| Mismo nombre, misma cuenta válida y mismo concepto | Usa una coincidencia. Una fila extra en el directorio por sí sola no crea un pago. |
| Mismo nombre con diferentes cuentas o conceptos | Pide elegir una fila del Excel. Ninguna viene seleccionada. |
| Misma cuenta con distintos nombres o con otra fila sin nombre | Avisa de que está compartida y exige comprobarla. |
| Nombre parecido, incompleto o distinto del informe | Sugiere candidatos o pide verificar al beneficiario. |
| IBAN que falta o falla los controles | El pago queda fuera de SEPA. Corrige el dato y vuelve a comprobarlo. |

Para comparar nombres, RemesaPro unifica mayúsculas, espacios y tildes en vocales. Distingue la ñ de la n. Un IBAN que pasa los controles puede pertenecer a otra persona. **Verifica la titularidad por un canal de confianza**, especialmente ante cambios de cuenta y homónimos.

**Copia sin duplicados** crea un archivo nuevo. Quita únicamente repeticiones del mismo nombre, IBAN válido y concepto. En esta limpieza conserva también las diferencias de acentuación en los nombres. Mantiene los conflictos y las filas incompletas para su revisión. La copia contiene únicamente las tres columnas de trabajo y la hoja Guía. Las demás hojas y columnas permanecen en el original. Tras revisar la copia, pulsa **Usar este Excel** y vuelve a analizar los gastos.

## 2. Analizar informes y peticiones

Selecciona la carpeta de gastos y la base de proveedores. Pulsa **Analizar archivos**. Si cancelas, la carpeta está vacía o falla la carga, se conserva la remesa anterior. La cancelación espera a que acabe el archivo en curso. Al cambiar una ruta, vuelve a analizar para usar la nueva selección.

- **Gastos** muestra los informes. En el PDF de Informe de Gastos se lee el nombre, la forma de pago, la moneda y el resumen, en español o inglés. Se respetan las continuaciones de la tabla y se separan los justificantes anexos.
- **En SEPA** muestra los reembolsos positivos en euros por transferencia con los datos validados. Si el informe indica 100 € de gastos y 80 € de provisión, se incluyen 20 € cuando el saldo cuadra.
- **Incidencias** explica cada exclusión. Las devoluciones, los saldos a cero, los pagos con tarjeta o en efectivo, las facturas pendientes, las divisas diferentes del euro y los resúmenes incoherentes quedan fuera.
- **Peticiones** muestra las solicitudes de fondos por separado y en modo de consulta. Haz doble clic para ver los datos y abrir el original. Estas solicitudes nunca se añaden al XML.
- **Duplicados** detecta pagos con el mismo IBAN e importe dentro de la remesa actual. Comprueba los justificantes. Si confirmas su inclusión, cada fila genera una transferencia. La aplicación no compara con remesas de otros días.

### Resolver una incidencia

1. Haz doble clic en **Archivo** o **Estado**. Abre el original y comprueba el importe. El saldo está protegido. Corrige en origen cualquier error de importe y vuelve a analizar.
2. Si hay varias opciones, verifica la fila del Excel, el nombre, el IBAN y el concepto antes de pulsar **Usar esta cuenta**. Si ninguna corresponde, usa **Editar manualmente**. Una asignación distinta del informe o del directorio requiere verificación expresa.
3. Los Excel antiguos, los PDF de otros formatos y los informes sin forma de pago inequívoca requieren revisión. Si aparece la casilla de confirmación, márcala solo después de comprobar el documento y que procede reembolsar en euros por transferencia.
4. Si necesitas modificar la base, usa la casilla **Guardar nombre e IBAN en la base de proveedores**. La revisión de cuentas por sí sola no modifica el libro. También se pueden guardar conceptos a petición tras generar el XML.

Puedes editar el nombre, IBAN y concepto con doble clic o F2. Ctrl+F busca, Ctrl+C y Ctrl+V copian y pegan celdas. Ctrl+Mayús+C y Ctrl+Mayús+V copian y pegan un proveedor. Supr quita gastos del listado y conserva los originales. **Deshacer** o Ctrl+Z en la tabla recupera el último cambio local. Los cambios escritos en el directorio y las exportaciones se conservan.

## 3. Revisar y exportar

**Guardar Excel** incluye los gastos en la hoja Remesa. Deja vacíos el IBAN y el importe de los pagos excluidos. La hoja Revisión detalla la procedencia, el saldo, la cuenta asignada y las comprobaciones manuales. Las peticiones se guardan en su propia hoja. Si solo hay peticiones, esa es la única hoja.

Revisa los datos del ordenante en **Configuración** y la fecha de ejecución. Desde la vista de gastos, abre **Vista previa XML**. Comprueba el número de transferencias, las cuentas y el total. La búsqueda y los filtros no limitan la exportación. Si una cuenta ha cambiado en el Excel de origen, se detiene la salida para que la revises. Si restauras una sesión anterior a esta versión, vuelve a analizar sus documentos.

**Generar SEPA XML** guarda un fichero local en formato `pain.001.001.03`. La aplicación muestra la ruta completa y no envía pagos. El banco determina los requisitos de admisión. Confirma los datos en su portal antes de autorizar una remesa.

Guarda la sesión, la configuración, los XLSX y los XML en una carpeta privada. Pueden contener datos bancarios en claro. Antes de guardar cambios en libros complejos, conserva el original. Las funciones avanzadas de Excel como firmas y objetos pueden perderse al reescribirlos.

## Inicio manual

Abre una terminal en la carpeta descomprimida. Para posteriores arranques basta con el último comando de tu plataforma.

### Windows con PowerShell

```powershell
py -3.13 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe process_remesa.py
```

### macOS o Linux

```sh
python3.13 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
.venv/bin/python process_remesa.py
```
