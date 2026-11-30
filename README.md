# Clasificador SUCS-AASHTO  v1.5

**Clasificador de suelos SUCS–AASHTO y generador de informes geotécnicos**  
GEOGROUP | Área de Investigación - GEOCODE | Facultad de Ingeniería Civil | Universidad Nacional de Ingeniería

Clasificador SUCS-AASHTO transforma los resultados de tamizado y límites de Atterberg de una muestra de suelo en una clasificación SUCS y AASHTO, gráficos y un informe PDF. Funciona localmente mediante un notebook de Python; no requiere programar para utilizarlo en el flujo habitual.

**¿Primera vez?** Sigue los pasos de instalación y ejecución de este README. Para los fundamentos, el uso detallado, ejemplos y código fuente comentado, consulta el [Manual GEOCODE](MANUAL_GEOCODE_Clasificador.md).

> **Alcance.** Herramienta académica y de apoyo al laboratorio. Aplica los criterios programados de ASTM D2487 y AASHTO M 145 / ASTM D3282, con convenciones académicas explícitas de precisión. No reemplaza la ejecución de los ensayos, la revisión de las normas aplicables ni la interpretación profesional.

## 1. Qué necesitas

- Python 3.10 o posterior, en una versión compatible con las dependencias instaladas.
- Visual Studio Code con las extensiones **Python** y **Jupyter** de Microsoft, o un entorno equivalente para notebooks.
- Microsoft Excel o una aplicación que recalcule y guarde los resultados de las fórmulas `.xlsx`.
- Conexión a internet para instalar las dependencias por primera vez. Para generar PDF se utiliza `typst` (biblioteca Python o ejecutable disponible en `PATH`), y `pypdf` verifica el número de páginas.

Los paquetes se instalan desde `requirements.txt`: `openpyxl`, `pandas`, `numpy`, `matplotlib`, `typst`, `pypdf` e `ipykernel`. No se fijan versiones específicas en el archivo suministrado.

## 2. Organización de la carpeta

Extrae el paquete completo si lo recibiste comprimido. La estructura necesaria para ejecutar el notebook es:

```text
GEOCODE/
├── GEOCODE_Clasificador.ipynb
├── requirements.txt
├── configuracion_reporte.json
├── README_GEOCODE.md
├── MANUAL_GEOCODE_Clasificador.md
├── entrada/
│   └── GEOCODE_Plantilla.xlsx
├── recursos/
│   ├── logo_institucion.png
│   └── logo_geogroup.png
└── salida/                         # Se crea durante la ejecución
```

El nombre de la carpeta raíz y del notebook puede variar. Los nombres del Excel, JSON y logotipos deben coincidir con los anteriores. Si los archivos descargados llevan sufijos como `(1)` o `(6)`, retíralos de las rutas de entrada que exige el programa. Los dos logotipos son necesarios incluso en el modo sin PDF. Si no los recibiste, solicítalos al distribuidor del programa.

## 3. Instalación y primera ejecución

1. Abre **VS Code → File → Open Folder** y selecciona la carpeta raíz Clasificador SUCS-AASHTO, no solo el notebook.
2. Abre `GEOCODE_Clasificador.ipynb` y selecciona un kernel Python en **Select Kernel**.
3. En una celda temporal de Jupyter, ejecuta:

   ```python
   %pip install -r requirements.txt
   ```

   También puedes utilizar el terminal de VS Code, situado en la carpeta raíz:

   ```bash
   python -m pip install -r requirements.txt
   ```

   Utiliza el mismo intérprete de Python que el kernel. Si tienes dudas, consulta su ruta desde una celda con `import sys; print(sys.executable)`.
4. Reinicia el kernel. Completa y guarda el Excel de entrada siguiendo el apartado siguiente.
5. Comprueba el JSON y los dos logotipos. En el notebook, mantén `GENERAR_PDF = True`.
6. Pulsa **Run All**. Las pruebas internas se ejecutan antes de procesar la muestra. Al finalizar se muestra la clasificación, el estado SUCS y la ruta del informe.
7. Abre el PDF en `salida/reportes/` y verifica los resultados antes de utilizarlos.

## 4. Preparar los datos de una muestra

Trabaja en la hoja **`Tamizado`** de `entrada/GEOCODE_Plantilla.xlsx`. Conserva las etiquetas, unidades y fórmulas de la plantilla. Las posiciones siguientes corresponden al Excel de distribución de v1.5:

| Dato | Celda o rango |
|---|---|
| Técnico responsable | E6 |
| Proyecto / solicitante / ubicación | B11 / B12 / B13 |
| Calicata / muestra / profundidad (m) | B14 / D14 / F14 |
| Tamices y aberturas (mm) | A19:B35 |
| Masa retenida corregida (g) | C19:C35 |
| Retenido parcial / acumulado / pasante (%) | D19:F35 (fórmulas) |
| FONDO: masa retenida (g) | C36 |
| Masa total (g) | C37 |
| Límite líquido / límite plástico (%) | C42 / C43 |

La muestra (`D14`) es obligatoria. El programa localiza `FONDO` y las etiquetas de LL y LP de forma dinámica, pero se recomienda no alterar la estructura de la hoja.

**Reglas de ingreso:**

- Escribe `-` en la masa de un tamiz no empleado; comprueba que las fórmulas de su fila devuelvan `-`. Un cero numérico significa un tamiz utilizado con masa nula, no un tamiz omitido.
- Los tamices N.º 4, 10, 40 y 200 requieren pasantes numéricos. Completa la masa del fondo y actualiza el total C37 para que coincida con la suma de masas. Revisa los acumulados si hay varios guiones consecutivos.
- Los pasantes deben estar entre 0 y 100 y no aumentar cuando disminuye la abertura. Un vacío en F no equivale a un guion.
- Para Atterberg, introduce LL y LP numéricos (LP no mayor que LL), ambos `NP`, o LL numérico con LP `NP` si así lo reportó el ensayo. Ambos vacíos indican ausencia de datos. El IP se calcula automáticamente; no se confunde `NP` con IP = 0.
- Recalcula el libro en Excel, guarda y cierra antes de ejecutar. `openpyxl` solo lee los valores calculados guardados; no ejecuta las fórmulas.

Para otra muestra, conserva una copia del Excel anterior, reemplaza los datos en la plantilla y vuelve a ejecutar el notebook. El programa procesa una muestra por ejecución.

## 5. Qué obtendrás

| Finos en base SUCS (P200) | Informe PDF | Cu y Cc para SUCS |
|---|---|---|
| Menos de 5 % | 2 hojas: curva granulométrica y la misma curva en A4 horizontal | Aplican |
| 5 % a 12 %, inclusive | 2 hojas: carta de Casagrande y curva en A4 horizontal | Aplican |
| Más de 12 % | 1 hoja vertical: carta de Casagrande | No aplican (`N/A`) |

Ambas figuras se exportan siempre en SVG y PNG, aunque el PDF solo inserte las que correspondan. La curva logarítmica incluye una región de finos hasta 0,01 mm como mínimo; puede extenderse según los datos. Los diámetros se marcan cuando se pueden calcular. Un D10 extrapolado se identifica con asterisco y línea discontinua; no equivale a una medición.

```text
salida/
├── registro_reportes.json
└── reportes/
    └── GG26-0001_M-01/                 # Ejemplo de nombre
        ├── Informe_GG26-0001_M-01.pdf
        ├── datos.json
        ├── reporte.typ
        ├── curva_granulometrica.svg
        ├── curva_granulometrica.png
        ├── carta_plasticidad.svg
        ├── carta_plasticidad.png
        ├── logo_institucion.png
        └── logo_geogroup.png
```

La numeración se propone según el año y el correlativo local. Se conserva el código y la fecha original para la misma combinación de proyecto, calicata y muestra; la hora de generación se actualiza. El registro se confirma solo tras compilar un PDF con la cantidad esperada de páginas. **No borres el registro si ya emitiste informes.** Respalda `salida/` antes de actualizar la instalación; evita emitir simultáneamente desde equipos con registros separados.

## 6. Interpretación y controles de precisión

- SUCS emplea LL, LP, IP, pasantes y Cu/Cc de decisión a dos decimales, con `ROUND_HALF_UP`. Los diámetros conservan su precisión de cálculo. AASHTO convierte sus parámetros de decisión a enteros y reporta un IG entero.
- La igualdad en la línea A se considera del lado arcilloso, respetando la zona CL-ML. El notebook utiliza adicionalmente un margen académico de **0,05 puntos porcentuales** debajo de A. Si cambia el símbolo, se marca `REVISION` y se informa el símbolo estricto. Este margen **no es una tolerancia ASTM**.
- `OK` significa que las reglas programadas asignaron un símbolo sin una condición que lo haga provisional; aun así, revisa las advertencias. `REVISION` exige revisar el resultado antes de emitirlo como definitivo. `INCOMPLETA` indica datos insuficientes. `No determinado` no es un grupo de suelo.
- `N/A` indica que Cu/Cc no se requieren para SUCS; `—` indica valor no disponible. Un asterisco indica coeficientes estimados. La ausencia de datos no justifica asumir una gradación P ni confundirla con NP.

Para una comparación estricta de la línea A a dos decimales, cambia en la sección 1 del notebook:

```python
TOLERANCIA_LINEA_A = Decimal("0.00")
```

El valor distribuido es `Decimal("0.05")`. No cambies este criterio únicamente para forzar un resultado esperado. Los indicadores `ES_TURBA`, `ES_A8` y `RELACION_LL_SECADO` solo se deben modificar con evidencia de campo o laboratorio. La clasificación por defecto no confirma organicidad.

## 7. Configuración y modo de prueba

Edita `configuracion_reporte.json` para actualizar los datos institucionales, título, normas y pie de contacto; el solicitante, la ubicación de extracción y el técnico se leen del Excel. Usa los logotipos autorizados de tu institución. El pie contiene además una referencia fija a FIC UNI en la plantilla Typst del notebook: si adaptas el producto a otra institución, revisa ese texto antes de distribuir informes.

Para procesar sin compilar el PDF, establece `GENERAR_PDF = False` en la sección 1 y ejecuta todas las celdas. Se crean figuras, JSON y Typst, pero no se confirma un correlativo nuevo. Los requisitos de Excel, configuración y logotipos se mantienen. Antes de emitir, restablece `True`.

## 8. Solución de problemas

| Síntoma | Qué hacer |
|---|---|
| No se encuentra la plantilla | Abre la raíz completa y verifica `entrada/GEOCODE_Plantilla.xlsx`. |
| `ModuleNotFoundError` | Instala `requirements.txt` desde el kernel correcto y reinicia. |
| Pasantes vacíos o masa incoherente | Revisa C:F, el total y el fondo; recalcula y guarda Excel. |
| Falta un tamiz obligatorio | Completa el ensayo; no inventes pasantes. |
| SUCS en revisión o no determinado | Consulta las observaciones y `datos.json`; verifica plasticidad o granulometría. |
| Error de Typst / PDF ausente | Revisa instalación, logotipos, JSON, `GENERAR_PDF` y mensajes del notebook. |
| El número de páginas es incorrecto | Revisa textos extensos, recursos y plantilla; para 5–12 % se esperan dos hojas. |
| Se muestran resultados antiguos | Guarda Excel, reinicia el kernel, ejecuta Run All y verifica la ruta del PDF. |

## 9. Documentación y alcance de la distribución

El [manual técnico y de usuario](MANUAL_GEOCODE_Clasificador.md) contiene la preparación detallada de datos, un caso reproducible, la interpretación geotécnica, el mapa de mantenimiento y el código completo de las siete celdas Python de v1.5. Abre el Markdown en la vista previa de VS Code (`Ctrl+Shift+V` en Windows) o en un visor que admita resaltado de sintaxis.

Las referencias normativas del reporte no implican certificación de cumplimiento ni realización automática de ensayos de humedad o hidrómetro. El código no incluye un ensayo de contenido de humedad; verifica además cualquier estimación de la curva y los resultados fronterizos antes de usar el informe fuera del entorno académico.

---

**Clasificador SUCS-AASHTO  v1.5 — precisión decimal** · GEOGROUP, FIC–UNI  
Documentación original: Tomy Brayan Tanta Verastegui.  
Contacto institucional según la configuración distribuida: geogrupo@uni.edu.pe.
