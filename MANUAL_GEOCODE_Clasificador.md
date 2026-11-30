# Clasificador SUCS-AASHTO v1.5

## Manual de usuario, fundamentos técnicos y código fuente comentado

**Clasificación automatizada de suelos SUCS–AASHTO**  
Universidad Nacional de Ingeniería · Facultad de Ingeniería Civil  
Grupo Estudiantil de Geotecnia – GEOGROUP · Área de Investigación - GEOCODE

Presidente: Cristhian Camilo Villarcorta Dueñas.  
Dir. de Investigación: Joseph Jhordan Arce Quinteros.

Proyecto desarrollado por:  
-  Tomy Brayan Tanta Verastegui
- Jose Javier Maccerhua Falconí
- Carlos Rodrigo Silvera Hurtado
- Diego Lucatoni Vasquez Lavado
- Aalhi Yacckelyne De la Cruz Vilca
- Brayan Arturo Cuadros Soto
- Gian Franco Altamirano Torres

| Información | Descripción |
|---|---|
| Versión documentada | 1.5 — precisión decimal |
| Aplicación | Clasificador local en Python / Jupyter Notebook |
| Entrada | Plantilla de Excel con datos de tamizado y Atterberg |
| Salida | Informe PDF, figuras SVG/PNG y registro JSON |
| Público | Estudiantes, técnicos, profesionales y responsables de mantenimiento |

> **Cómo leer este manual.** Si vas a utilizar "Clasificador SUCS-AASHTO" por primera vez, comienza por los capítulos 1 a 5. Los capítulos 6 a 8 explican los criterios geotécnicos y un caso reproducible. Los capítulos 9 a 15 contienen el código fuente íntegro, acompañado de explicaciones sobre su propósito, entradas, salidas y controles. No es necesario escribir código para el flujo habitual.

> **Vista recomendada:** abre este archivo en la vista previa Markdown de Visual Studio Code (`Ctrl+Shift+V` en Windows). Los bloques `python`, `json`, `bash` y `text` se muestran en recuadros monoespaciados; los lenguajes reconocidos reciben resaltado de sintaxis según el tema del visor. El Markdown no fija una paleta RGB universal, por lo que los colores se mantienen como resaltado nativo, igual que en el manual original.

## Contenido

1. [Presentación y alcance](#1-presentación-y-alcance)
2. [Instalación y estructura](#2-instalación-y-estructura)
3. [Preparación de los datos](#3-preparación-de-los-datos)
4. [Ejecución y revisión del informe](#4-ejecución-y-revisión-del-informe)
5. [Configuración del producto](#5-configuración-del-producto)
6. [Fundamentos de granulometría y SUCS](#6-fundamentos-de-granulometría-y-sucs)
7. [AASHTO y precisión numérica](#7-aashto-y-precisión-numérica)
8. [Casos prácticos](#8-casos-prácticos)
9. [Código: configuración y utilidades](#9-código-configuración-y-utilidades)
10. [Código: entrada y granulometría](#10-código-entrada-y-granulometría)
11. [Código: clasificación SUCS y AASHTO](#11-código-clasificación-sucs-y-aashto)
12. [Código: figuras vectoriales](#12-código-figuras-vectoriales)
13. [Código: plantilla Typst y controlador](#13-código-plantilla-typst-y-controlador)
14. [Código: pruebas de validación](#14-código-pruebas-de-validación)
15. [Código: ejecución principal](#15-código-ejecución-principal)
16. [Mantenimiento y solución de problemas](#16-mantenimiento-y-solución-de-problemas)
17. [Alcance de la validación y referencias](#17-alcance-de-la-validación-y-referencias)

---

## 1. Presentación y alcance

Clasificador SUCS-AASHTO es una aplicación de apoyo a la caracterización geotécnica de suelos. A partir de una muestra con resultados de laboratorio, organiza los datos, comprueba su coherencia, calcula parámetros granulométricos, aplica las reglas de clasificación programadas y prepara un informe reproducible. El programa principal es un único notebook de Python; los archivos Excel, JSON y logotipos son recursos externos.

El sistema no realiza ensayos físicos ni reemplaza al responsable técnico. Su función es automatizar el tratamiento de resultados de tamizado y límites de consistencia. Los símbolos SUCS se basan en ASTM D2487 y los grupos AASHTO en M 145 / ASTM D3282, con convenciones académicas declaradas. La aplicación no acredita el cumplimiento íntegro de una norma ni determina automáticamente la aptitud de un suelo para una obra.

### 1.1 Flujo de trabajo

```text
Datos del ensayo → Plantilla Excel (Tamizado)
                          │
                          ▼
                  Lectura y control de calidad
                          │
                          ▼
              Granulometría y límites de Atterberg
                          │
             ┌────────────┴────────────┐
             ▼                         ▼
      Base SUCS (≤ 75 mm)     Pasantes originales AASHTO
             │                         │
             ▼                         ▼
      Símbolo y estado SUCS      Grupo e índice de grupo
             └────────────┬────────────┘
                          ▼
              Resultados + gráficos SVG/PNG
                          │
                          ▼
              datos.json + plantilla Typst + logos
                          │
                          ▼
                   PDF de 1 o 2 páginas
                   Registro local de emisión
```

**Interpretación técnica.** La separación de la lectura, los cálculos y la presentación permite rastrear el origen de los resultados. En particular, la curva y los coeficientes SUCS utilizan la base granulométrica que corresponde a la fracción pasante de 75 mm, mientras que AASHTO recibe los pasantes originales preparados a dos decimales.

## 2. Instalación y estructura

### 2.1 Requisitos

| Recurso | Finalidad |
|---|---|
| Python 3.10 o posterior | Ejecutar el código; elegir una versión compatible con los paquetes |
| Visual Studio Code | Abrir el proyecto y ejecutar el notebook |
| Extensiones Python y Jupyter | Seleccionar intérprete y kernel |
| Excel o equivalente | Introducir datos, recalcular y guardar las fórmulas |
| `requirements.txt` | Instalar bibliotecas de Python |
| Typst y pypdf | Compilar y verificar la paginación del PDF |

La instalación inicial puede requerir internet. Las dependencias externas declaradas son:

| Biblioteca | Uso |
|---|---|
| `openpyxl` | Lectura de celdas y resultados guardados de fórmulas Excel |
| `numpy` | Arreglos numéricos y gráficos |
| `pandas` | Resumen tabular de la ejecución |
| `matplotlib` | Curva granulométrica, carta de plasticidad y exportación gráfica |
| `typst` | Composición y compilación PDF (también se admite la CLI) |
| `pypdf` | Conteo de páginas |
| `ipykernel` | Ejecución en Jupyter |

Los módulos `decimal`, `pathlib`, `datetime`, `json`, `math`, `re`, `shutil`, `subprocess`, `textwrap`, `typing` y `unicodedata` pertenecen a la biblioteca estándar. El archivo de requisitos suministrado enumera paquetes sin versiones fijadas; no se garantiza compatibilidad con todas sus versiones futuras.

### 2.2 Estructura mínima de distribución

```text
GEOCODE/
├── GEOCODE_Clasificador.ipynb
├── README_GEOCODE.md
├── MANUAL_GEOCODE_Clasificador.md
├── requirements.txt
├── configuracion_reporte.json
├── entrada/
│   └── GEOCODE_Plantilla.xlsx
├── recursos/
│   ├── logo_institucion.png
│   └── logo_geogroup.png
└── salida/                             # Generada durante el uso
```

El nombre de la carpeta raíz y del notebook puede variar. El programa busca `entrada/GEOCODE_Plantilla.xlsx` en el directorio de trabajo, en una subcarpeta `Clasificador SUCS-AASHTO` o en sus padres. Utiliza los nombres de archivo exactos del esquema. Si los archivos descargados contienen sufijos `(1)` o `(6)`, renombra las copias destinadas a la estructura del proyecto. Ambos logotipos deben existir en `recursos/`, incluso si se usa el modo sin PDF.

### 2.3 Instalación paso a paso

1. Extrae el paquete completo si se distribuye en ZIP. No ejecutes desde el archivo comprimido.
2. Abre Visual Studio Code y selecciona **File → Open Folder**. Elige la carpeta raíz de Clasificador SUCS-AASHTO.
3. Abre `GEOCODE_Clasificador.ipynb` y selecciona **Select Kernel** para elegir un intérprete Python.
4. Instala los paquetes desde una celda temporal del notebook:

   ```python
   %pip install -r requirements.txt
   ```

   Alternativamente, en la terminal situada en la raíz:

   ```bash
   python -m pip install -r requirements.txt
   ```

5. Si utilizas un terminal, comprueba que el kernel corresponde al mismo intérprete. En una celda puedes consultar:

   ```python
   import sys
   print(sys.executable)
   ```

6. Reinicia el kernel después de instalar. Si Typst no está disponible como biblioteca, instala el compilador CLI y comprueba que `typst` esté accesible en `PATH`. La alternativa CLI solo se activa cuando falla la importación de la biblioteca.
7. Revisa el Excel, el JSON y los dos logotipos antes de ejecutar todas las celdas.

## 3. Preparación de los datos

### 3.1 Hoja de entrada y campos administrativos

Abre `entrada/GEOCODE_Plantilla.xlsx`, hoja **Tamizado**. El notebook obtiene los metadatos directamente del libro, no de la configuración institucional. Introduce una muestra por ejecución.

| Campo | Celda | Requisito |
|---|---|---|
| Técnico responsable | E6 | Nombre que aparecerá en la firma |
| Proyecto | B11 | Identidad del proyecto |
| Solicitante | B12 | Persona u organización solicitante |
| Ubicación | B13 | Lugar de extracción de la muestra |
| Calicata | B14 | Identificador de campo |
| Muestra | D14 | Obligatorio; identifica la muestra y el nombre del informe |
| Profundidad | F14 | Metros, no negativa; puede quedar vacía |

La fecha de emisión proviene del reloj del programa (UTC−5), no de la fecha E7 del Excel. Los campos B15 y D15 de balanza y horno no son utilizados por el lector actual. Los datos administrativos vacíos, excepto la muestra obligatoria, se representan como «No indicado».

### 3.2 Granulometría por tamizado

| Columna | Contenido | Unidad |
|---|---|---|
| A | Denominación del tamiz | — |
| B | Abertura del tamiz | mm |
| C | Masa retenida corregida | g |
| D | Porcentaje parcial retenido | % |
| E | Porcentaje retenido acumulado | % |
| F | Porcentaje acumulado que pasa | % |

En la plantilla suministrada, las filas 19–35 corresponden a tamices de 3 pulgadas a N.º 200; `FONDO` está en la fila 36 y la masa total en C37. El lector localiza dinámicamente una única fila `FONDO` entre A19 y A60 y recorre las filas de tamices anteriores. Mantén el orden descendente de las aberturas.

**Pasos de ingreso:**

1. Introduce en C las masas retenidas corregidas medidas en el laboratorio, incluyendo C36 para el fondo. Los tamices utilizados con masa nula deben llevar cero.
2. Para un tamiz no empleado, escribe `-` en C y verifica que F también muestre `-`. No confundas un dato faltante con un tamiz no utilizado.
3. Actualiza C37 con la masa total (en la plantilla examinada es un valor numérico, no una suma automática). Conserva las fórmulas de D, E y F. Comprueba que funcionen aun con varios tamices omitidos consecutivamente.
4. Verifica que los pasantes de N.º 4 (4,75 mm), N.º 10 (2,00 mm), N.º 40 (0,425 mm) y N.º 200 (0,075 mm) sean numéricos. No se permite omitir estos datos en el flujo completo.
5. Recalcula el libro, guarda y cierra el archivo. El lector `openpyxl` utiliza `data_only=True`; Python no ejecuta las fórmulas por sí mismo.

**Control de calidad implementado:** se exigen masas no negativas, masa total positiva, aberturas positivas y descendentes, al menos dos tamices empleados, pasantes en [0, 100] y no crecientes al reducirse la abertura. Se compara el total informado con la suma de masas (margen máximo entre 0,05 g y 0,001 % de la masa total), y cada pasante con el calculado a partir de masas (0,06 puntos porcentuales). También se verifica la correspondencia del N.º 200 con el porcentaje de fondo. Estos son controles internos del programa, no tolerancias universales de aceptación de un ensayo.

El fondo representa el material de menor tamaño que la última malla; su masa se contabiliza, pero la fila con abertura cero nunca entra en la escala logarítmica ni se utiliza como diámetro medido.

### 3.3 Límites de Atterberg

En el Excel suministrado, LL está en **C42** y LP en **C43**. El lector identifica las filas por las etiquetas «Límite Líquido» y «Límite Plástico» de la columna A, dentro del bloque posterior al fondo. No borres ni dupliques esas etiquetas.

| LL | LP | Tratamiento |
|---|---|---|
| Numérico | Numérico | Se valida LP ≤ LL y se calcula IP = LL − LP con dos decimales |
| Numérico | NP | Se conserva LL; LP e IP son NP |
| NP | NP | Ensayo no plástico; no se inventa IP medido |
| Vacío | Vacío | Datos ausentes |
| Otras combinaciones | — | Error de coherencia |

Los valores de LL y LP se ingresan como porcentajes, no como fracciones de uno. No uses el valor `0` para reemplazar NP. La lógica AASHTO utiliza IP equivalente a cero para las comparaciones NP, manteniendo explícito el estado; SUCS asigna ML o MH según LL disponible y el criterio programado.

## 4. Ejecución y revisión del informe

### 4.1 Ejecutar una muestra

Con el Excel guardado y la carpeta abierta, selecciona **Restart Kernel** y **Run All**. El notebook carga las funciones, ejecuta las pruebas internas y después llama a `ejecutar_geocode()`. No es necesario copiar bloques de este manual en el notebook. Si una prueba o validación falla, corrige su causa y vuelve a ejecutar; no elimines las comprobaciones para obtener un PDF.

La última celda imprime la ruta de salida y presenta un resumen con identificación, pasantes, coeficientes, SUCS, estado y AASHTO. Para otra muestra, respalda el Excel anterior y actualiza la plantilla. No cambies el identificador de una muestra por error, ya que participa en la clave de emisión.

### 4.2 Contenido y número de páginas

| P200 de base SUCS | Página 1 (A4 vertical) | Página 2 | Cu/Cc |
|---|---|---|---|
| < 5 % | Datos, resultados y curva granulométrica | — | Aplican |
| 5–12 % inclusive | Datos, resultados y carta de plasticidad | Curva granulométrica, A4 horizontal | Aplican |
| > 12 % | Datos, resultados y carta de plasticidad | — | N/A |

El programa exporta ambas figuras con independencia de las que se inserten en el PDF. El controlador prueba varias alturas de la primera gráfica (8,1 a 4,0 cm) hasta obtener el número esperado de páginas. Si no lo consigue, detiene la emisión nueva. No se bloquea la emisión únicamente por un estado SUCS `REVISION` o `INCOMPLETA`: corresponde al usuario revisar el resultado.

### 4.3 Archivos de salida

```text
salida/
├── registro_reportes.json
└── reportes/
    └── GG26-0001_M-01/                 # Ejemplo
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

| Archivo | Uso |
|---|---|
| PDF | Informe a revisar y entregar, si corresponde |
| `datos.json` | Resultados, entradas relevantes, datos originales, diagnósticos y metadatos |
| `reporte.typ` | Fuente de composición del informe, regenerada por el notebook |
| SVG | Figuras vectoriales incorporadas al PDF |
| PNG | Vistas previas o figuras para otros documentos |
| `registro_reportes.json` | Historial local de códigos de emisión |

### 4.4 Numeración y conservación de registros

Se genera un identificador `GG<aa>-<correlativo>`. La clave del informe combina proyecto, calicata e identificador de muestra. Una identidad ya registrada conserva su código y fecha original; la hora y fecha de generación se actualizan. El nuevo correlativo se confirma únicamente después de obtener un PDF válido con el número esperado de páginas. Volver a generar la misma identidad puede sobrescribir sus archivos de salida.

Conserva una copia del Excel y del informe aprobado. Respalda `salida/registro_reportes.json` antes de una actualización. El registro es local, no un sistema de emisión concurrente; no es apropiado para varios operadores emitiendo simultáneamente sin coordinación.

### 4.5 Lista de comprobación del informe

- [ ] La identidad, profundidad y técnico corresponden a la muestra real.
- [ ] Las masas, pasantes y límites de Atterberg coinciden con los resultados del ensayo.
- [ ] Las fracciones SUCS suman 100 % y la normalización, si se realizó, está justificada.
- [ ] La curva muestra los diámetros disponibles, sin confundir estimaciones con mediciones.
- [ ] La clasificación, sus alternativas y los estados de revisión se han interpretado.
- [ ] Los logotipos, datos institucionales y número de páginas son correctos.
- [ ] Se conservó el PDF y la evidencia de laboratorio para revisión posterior.

## 5. Configuración del producto

### 5.1 Archivo institucional JSON

`configuracion_reporte.json` contiene los textos comunes del informe. Se validan título, normas, universidad, facultad, grupo, laboratorio, dirección, teléfonos, correo y LinkedIn como cadenas no vacías. No se obtienen de este archivo el técnico, solicitante ni ubicación de la muestra.

La estructura siguiente es una guía de edición (ejemplo abreviado con textos de sustitución):

```json
{
  "institucion": {
    "universidad": "Nombre de la universidad",
    "facultad": "Nombre de la facultad",
    "grupo": "Nombre del grupo o institución",
    "laboratorio": "Laboratorio geotécnico"
  },
  "titulo": "REPORTE DE CLASIFICACIÓN SUCS-AASHTO",
  "normas": "ASTM - D2216; D6913; D4318; D2487; D3282",
  "pie": {
    "direccion": "Dirección institucional",
    "telefonos": "Teléfonos de contacto",
    "correo": "Correo institucional",
    "linkedin": "Perfil institucional"
  },
  "metadatos_opcionales": {
    "observacion": null,
    "contenido_humedad": null,
    "limite_contraccion": null
  }
}
```

El lector conserva esos tres metadatos opcionales en la configuración de salida, pero la plantilla Typst actual no los inserta como resultados de ensayo. En particular, el rótulo D2216 no implica que el programa calcule humedad. Las claves antiguas `solicitante`, `ubicacion` y `responsable` del JSON suministrado se ignoran.

**Adaptación institucional:** sustituye los logotipos por archivos PNG autorizados y modifica los textos del JSON. La plantilla del notebook incluye la referencia fija `FIC UNI` en el pie, además de los nombres de archivo de los logotipos; si se adapta a otra institución, revisa también ese texto fijo.

### 5.2 Parámetros del notebook

| Parámetro | Valor distribuido | Uso |
|---|---|---|
| `GENERAR_PDF` | `True` | Compilar informe o trabajar en modo de prueba |
| `ES_TURBA` | `False` | Identificación visual sustentada de turba (SUCS) |
| `ES_A8` | `False` | Identificación orgánica visual AASHTO |
| `RELACION_LL_SECADO` | `None` | Relación LL seco/LL sin secar, para evaluar organicidad |
| `TOLERANCIA_LINEA_A` | `Decimal("0.05")` | Margen académico; 0 para comparación estricta a 2 decimales |
| `MARGEN_FRONTERA_SUCS` | `1.0` | Margen de aviso y sensibilidad; no es tolerancia normativa |
| `TOLERANCIA_CERO` | `1e-8` | Control de pequeños residuos numéricos |
| `DECIMALES_ATTERBERG`, `DECIMALES_GRANULOMETRIA`, `DECIMALES_COEFICIENTES` | `2` | Convención declarada; el redondeo efectivo está fijado en `redondear_2()` |

Los indicadores orgánicos no sustituyen una identificación técnica. El flujo de Excel sigue exigiendo los datos de granulometría aunque se active `ES_TURBA` o `ES_A8`. Las constantes `DECIMALES_*` no parametrizan por sí solas toda la implementación; no basta con cambiarlas para cambiar la precisión del programa.

Para comprobar los cálculos sin emitir un informe nuevo, cambia temporalmente:

```python
GENERAR_PDF = False
```

Se crean las figuras y archivos intermedios, sin confirmar un correlativo nuevo. El modo sigue necesitando el JSON institucional y los dos logotipos; no elimina los archivos previos que pudieran existir. Restablece `True` para la emisión.

---

## 6. Fundamentos de granulometría y SUCS

### 6.1 Fracciones y base de clasificación

Se denomina P4 al porcentaje pasante del N.º 4 y P200 al pasante del N.º 200. Para SUCS se considera la fracción pasante de 75 mm. Si P75 es menor a 100 %, el programa normaliza los pasantes de esa fracción mediante `P_base = 100 × P_original / P75`. La tabla original del ensayo y los datos AASHTO conservan su base de origen; la curva y los coeficientes de SUCS usan la base normalizada, cuando corresponde.

```text
Grava (%) = 100 − P4
Arena (%) = P4 − P200
Finos (%) = P200
```

Estos porcentajes se redondean a dos decimales después de la normalización. Si no se puede verificar P75, se conserva el cálculo con una advertencia de revisión; no se debe considerar confirmada la base. Si un tamiz menor tiene 100 % pasante, el código acepta esa evidencia de que todo pasa 75 mm.

### 6.2 Diámetros y gradación

Los diámetros D10, D30 y D60 representan los tamaños para los que pasa el 10 %, 30 % y 60 % de la muestra, respectivamente. Para dos puntos que encierran el porcentaje objetivo `P`, el código interpola linealmente respecto del logaritmo del diámetro:

```text
log10(DP) = log10(Da) + [(P − Pa)/(Pb − Pa)] × log10(Db/Da)
DP        = 10 ^ log10(DP)
Cu        = D60 / D10
Cc        = D30² / (D10 × D60)
```

Los diámetros se conservan sin redondeo prematuro. Si la curva contiene una meseta con varios diámetros para el porcentaje buscado, no se asigna un diámetro único.

**Extrapolación controlada.** Con 10 % < P200 ≤ 12 %, D10 puede quedar por debajo del N.º 200. GEOCODE puede estimarlo a partir de los dos puntos de menor abertura si el menor coincide con el N.º 200, existe pendiente positiva y la extrapolación no supera una década logarítmica. Si no se satisfacen las condiciones, el valor queda pendiente. Los Cu/Cc estimados se identifican con asterisco, el tramo extrapolado se representa de forma discontinua y el símbolo SUCS se marca en revisión. Este procedimiento interno no sustituye un ensayo de granulometría fina; no constituye una determinación experimental de D10.

### 6.3 Árbol de decisión SUCS

| Finos en base SUCS | Decisión |
|---|---|
| P200 < 5 % | Suelo grueso limpio, gradación W/P |
| 5 % ≤ P200 ≤ 12 % | Símbolo dual de gradación y plasticidad |
| 12 % < P200 < 50 % | Suelo grueso con finos, carácter M/C o mixto |
| P200 ≥ 50 % | Suelo fino, plasticidad y, si procede, organicidad |

Para los suelos gruesos, si grava > arena se asigna G; en caso contrario S. Para W se requiere Cu ≥ 4 en grava o Cu ≥ 6 en arena, junto con 1 ≤ Cc ≤ 3. Si se incumple alguna condición se asigna P. Si faltan coeficientes necesarios, no se asigna P por defecto. Las comparaciones W/P se realizan con Cu y Cc a dos decimales; si el redondeo cambia la gradación respecto del valor calculado, el estado es `REVISION`.

### 6.4 Carta de plasticidad

```text
Línea A: IP_A = max(4, 0,73 × (LL − 20))
Línea U (tramo inclinado): IP_U = 0,90 × (LL − 8)
Diferencia A: ΔIP = IP − IP_A
```

La línea A tiene un tramo horizontal hasta aproximadamente LL = 25,48. La línea U incorpora el tramo vertical LL = 16 hasta IP = 7,20 en la implementación. U es un límite empírico de control; no crea un grupo SUCS adicional. Si un punto queda fuera de U y la plasticidad interviene en la clasificación, se marca `REVISION`.

| Grupo de finos inorgánicos | Regla estricta a dos decimales |
|---|---|
| ML | LL < 50 e IP < 4, o por debajo de A |
| CL-ML | LL < 50, 4 ≤ IP ≤ 7, en o encima de A |
| CL | LL < 50, IP > 7, en o encima de A |
| MH | LL ≥ 50, debajo de A |
| CH | LL ≥ 50, en o encima de A |

**Igualdad y criterio académico.** La igualdad se incluye del lado arcilloso, respetando IP = 4–7. En el modo distribuido, `TOLERANCIA_LINEA_A = Decimal("0.05")` amplía ese lado hasta una diferencia de −0,05 pp, sin cambiar LL, IP ni la posición gráfica de la muestra. Si altera el símbolo, se marca `REVISION` y se registra la clasificación estricta. Este criterio no figura como tolerancia en ASTM D2487; debe validarse antes de un uso profesional o normativo. El margen de sensibilidad de 1 pp sirve para explorar alternativas y advertencias, no para asignar automáticamente otro símbolo.

### 6.5 Símbolos duales y naturaleza de los finos

| Gradación (5–12 % de finos) | ML/MH | CL/CH/CL-ML |
|---|---|---|
| GW | GW-GM | GW-GC |
| GP | GP-GM | GP-GC |
| SW | SW-SM | SW-SC |
| SP | SP-SM | SP-SC |

Cuando 12 % < P200 < 50 %, los grupos ML/MH producen GM o SM, CL/CH producen GC o SC y CL-ML produce GC-GM o SC-SM. Para P200 ≥ 50 %, CL-ML se asigna directamente cuando corresponde. No se confunden los símbolos duales normativos con las alternativas de sensibilidad.

Si existe una relación de LL secado/sin secar menor que 0,75, el código evalúa OL u OH en suelos finos. La identificación de Pt es externa mediante observación de campo y laboratorio; el software no la deduce de la carta. Los nombres de grupo del notebook son descripciones de la clasificación, no una descripción visual completa del suelo.

## 7. AASHTO y precisión numérica

### 7.1 Criterio AASHTO

El módulo AASHTO utiliza P10, P40, P200 y LL/IP (o NP). Prepara los datos con dos decimales y luego convierte los valores de decisión a enteros mediante `ROUND_HALF_UP`. Si el P200 entero es ≤ 35 %, se evalúan A-1-a, A-1-b, A-3 y A-2; si es > 35 %, se evalúan A-4 a A-7. A-7-5 se distingue de A-7-6 mediante IP ≤ LL − 30. A-8 exige la identificación visual configurada.

El índice de grupo (IG) se calcula con los parámetros enteros de decisión:

```text
IG = (F − 35) × [0,2 + 0,005 × (LL − 40)]
     + 0,01 × (F − 15) × (IP − 10)
```

F es P200. Para A-2-6 y A-2-7 se emplea solo el término de plasticidad; A-1-a, A-1-b, A-3, A-2-4 y A-2-5 reciben IG=0 en el código. También se aplica la convención académica NP → IG=0. El IG negativo se limita a cero y se redondea al entero más cercano al final. A-8 no lleva IG. La implementación no limita por separado cada término negativo; si se requiere cumplimiento contractual estricto, contrasta estas reglas con la edición normativa aplicable.

### 7.2 Política de precisión de v1.5

| Variable | Criterio implementado |
|---|---|
| Masas | Precisión original leída del Excel |
| LL, LP | Dos decimales, redondeo convencional `ROUND_HALF_UP` |
| IP | Diferencia de LL y LP preparados; dos decimales |
| Pasantes y fracciones SUCS | Dos decimales; normalización antes del redondeo |
| Líneas A/U y diferencias | Dos decimales en el clasificador |
| D10, D30, D60 | Precisión completa de interpolación/extrapolación |
| Cu y Cc | Cocientes sin redondear en JSON; decisión y reporte a dos decimales |
| AASHTO | Decisión por enteros; IG final entero |

La regla de dos decimales para Atterberg es una convención del proyecto académico; no debe interpretarse como una afirmación de que ASTM D4318 exige presentar esos valores con dos decimales. Los datos originales se mantienen en las estructuras de salida cuando están disponibles. `Decimal` evita discrepancias típicas de la aritmética binaria en las comparaciones; la interpolación logarítmica y las figuras utilizan `float`.

### 7.3 Estados y trazabilidad

| Estado / indicación | Interpretación operativa |
|---|---|
| `OK` | Se asignó un símbolo por las reglas programadas, sin condición que lo convierta en provisional; aún puede haber advertencias |
| `REVISION` | Resultado provisional o caso que requiere verificación (p. ej. U, tolerancia A, gradación redondeada, extrapolación o base no verificada) |
| `INCOMPLETA` | No se dispone de los parámetros necesarios para una clasificación |
| `No determinado` | Texto de presentación para un símbolo o grupo no asignado |
| `Sensibilidad` | Grupos alternativos que pueden resultar de variaciones de LL/IP, no símbolos asignados |
| `N/A` | Cu y Cc no son requeridos por SUCS |
| `—` | Dato o coeficiente no disponible |
| `*` | Coeficiente o diámetro estimado por extrapolación |

Consulta `datos.json`, especialmente `atterberg.originales`, `base_sucs`, `sucs.datos_calculados`, `sucs.advertencias`, `sucs.simbolo_estricto` (si existe) y `aashto.datos`, para rastrear los parámetros empleados. Un PDF correctamente paginado no implica que el resultado esté aprobado técnicamente.

## 8. Casos prácticos

### 8.1 Primera ejecución reproducible: M-03

La plantilla Excel de referencia contiene la muestra M-03. Los valores siguientes se obtuvieron al ejecutar las funciones de lectura, granulometría y clasificación del notebook documentado con ese archivo, sin modificar sus resultados guardados.

| Parámetro | Resultado |
|---|---:|
| Masa total / fondo (g) | 1000,00 / 36,40 |
| P4 / P10 / P40 / P200 (%) | 96,96 / 94,25 / 82,47 / 3,64 |
| Grava / arena / finos (%) | 3,04 / 93,32 / 3,64 |
| LL / LP / IP (%) | 2,36 / 0,96 / 1,40 |
| D10 / D30 / D60 (mm, aproximados) | 0,10612 / 0,18600 / 0,29834 |
| Cu / Cc de decisión | 2,81 / 1,09 |
| SUCS | SP — Arena pobremente gradada |
| Estado SUCS | OK |
| AASHTO | A-2-4(0) |

**Interpretación geotécnica.** P200 = 3,64 % indica una arena limpia según SUCS; Cu < 6 impide asignar SW aunque Cc esté en el intervalo de buena gradación. La carta no interviene en la asignación SUCS con menos de 5 % de finos. AASHTO produce A-2-4(0) según sus parámetros enteros. Esta salida reproduce el algoritmo y no certifica que los valores de Atterberg del archivo de ejemplo sean representativos de un ensayo real. Por el porcentaje de finos, el PDF esperado tiene una hoja con curva granulométrica.

### 8.2 Lectura de un informe de dos páginas: M-10

El archivo `Informe_GG26-0015_M-10.pdf` de referencia ilustra la presentación de un material con símbolo dual. No corresponde al Excel M-03 anterior ni se presupone generado con idéntico código fuente.

| Resultado visible en el PDF de ejemplo | Valor |
|---|---:|
| LL / LP / IP (%) | 76 / 75,85 / 0,15 |
| Grava / arena / finos (%) | 45,06 / 47,88 / 7,06 |
| Cu / Cc | 64,94 / 0,19 |
| SUCS | SP-SM |
| AASHTO | A-1-b(0) |

En la página 1 se observan las tablas, el símbolo y la carta de plasticidad. En la página 2, en A4 horizontal, aparece la curva granulométrica con las bandas de grava, arena y finos, la escala logarítmica extendida y las marcas D10, D30 y D60. Como Cc < 1, la arena es pobremente gradada; el punto de Casagrande queda bajo A, de modo que el segundo símbolo es SM. El informe muestra pasantes a un decimal en su tabla; el notebook v1.5 documentado los formatea a dos decimales, por lo que no se debe usar ese PDF anterior como referencia exacta de formato numérico.

### 8.3 Frontera de Casagrande

Caso de regresión incluido en las pruebas: P4 = 92 %, P200 = 38 %, LL = 46,92 %, LP = 27,31 % e IP = 19,61 %. Con la línea A evaluada a dos decimales se obtiene 19,65 % y ΔIP = −0,04 pp.

| Modo | Resultado |
|---|---|
| Tolerancia académica 0,05 | SC, `REVISION`; símbolo estricto SM |
| Tolerancia 0,00 | SM (comparación estricta a dos decimales) |

En ambos casos se conserva el punto real. Este ejemplo explica por qué una clasificación cercana a A puede exigir una nota de revisión, aunque la presentación visual parezca coincidir con la línea.

---

# Código fuente y explicación técnica

Los capítulos siguientes reproducen las siete celdas Python del notebook final, en su orden original (índices 2, 4, 6, 8, 10, 12 y 14, contando desde cero). Las explicaciones son externas al código para mantener su integridad. El código se conserva completo, incluyendo comentarios, sangrías, cadenas Typst y pruebas; no se añaden numeraciones dentro del bloque que impidan copiarlo. La ejecución recomendada continúa siendo el notebook, no este archivo de documentación.

## 9. Código: configuración y utilidades

**Sección 1 del notebook — celda 2.** Carga bibliotecas, detecta la ruta raíz, define parámetros operativos y establece funciones comunes de conversión, redondeo y preparación de Atterberg.

| Función / variable | Responsabilidad |
|---|---|
| `CARPETA_PROYECTO`, `DIR_*`, `RUTA_*` | Localizar entradas, recursos, salida y registro |
| `_numero_opt()`, `_numero_req()` | Leer valores finitos; admitir coma decimal y diferenciar ausencias |
| `_es_marca_np()`, `_interpretar_atterberg()` | Reconocer NP y separar estados de entrada |
| `_decimal()`, `redondear_2()`, `_r2()` | Redondeo decimal y conversión compatible con JSON/figuras |
| `_fracciones_2()` | Calcular porcentajes coherentes de grava, arena y finos |
| `_preparar_plasticidad()` | Validar LL, LP e IP, preparar dos decimales y conservar NP |
| `_fecha_peru()`, `_slug()` | Fecha/hora UTC−5 y nombres seguros de carpeta |

La ruta se valida antes de iniciar los cálculos. Para datos directos de LL, LP e IP, la función admite una diferencia máxima de 0,20 entre el IP recibido y LL − LP antes de recalcularlo; el Excel normalmente aporta solo LL y LP.

**Código fuente completo — celda Python 2** (índice del archivo, desde 0).

```python
from __future__ import annotations

from datetime import datetime, timezone, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Optional
import json
import math
import re
import shutil
import subprocess
import textwrap
import unicodedata

import matplotlib.pyplot as plt
import matplotlib.ticker as ticker
from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.figure import Figure
from matplotlib.patches import Rectangle
import numpy as np
import openpyxl
import pandas as pd

CARPETA_PROYECTO = next(
    (p for p in [Path.cwd().resolve(), Path.cwd().resolve() / "GEOCODE_FINAL", *Path.cwd().resolve().parents]
     if (p / "entrada" / "GEOCODE_Plantilla.xlsx").exists()),
    Path.cwd().resolve(),
)
DIR_ENTRADA = CARPETA_PROYECTO / "entrada"
DIR_RECURSOS = CARPETA_PROYECTO / "recursos"
DIR_SALIDA = CARPETA_PROYECTO / "salida"
RUTA_REGISTRO = DIR_SALIDA / "registro_reportes.json"
RUTA_CONFIG_REPORTE = CARPETA_PROYECTO / "configuracion_reporte.json"

if not (DIR_ENTRADA / "GEOCODE_Plantilla.xlsx").is_file():
    raise FileNotFoundError("No se encontró entrada/GEOCODE_Plantilla.xlsx. Abre la carpeta del proyecto en VS Code.")

GENERAR_PDF = True
ES_TURBA = False            # True solo con identificación visual sustentada
ES_A8 = False               # True solo con identificación orgánica visual AASHTO
RELACION_LL_SECADO = None   # LL secado / LL natural (< 0.75 indica organicidad en finos)
TOLERANCIA_CERO = 1e-8
GEOCODE_VERSION = "1.5 — precisión decimal"
DECIMALES_ATTERBERG = 2
DECIMALES_GRANULOMETRIA = 2
DECIMALES_COEFICIENTES = 2
TOLERANCIA_LINEA_A = Decimal("0.05")  # Criterio académico; 0 = estricto.
MARGEN_FRONTERA_SUCS = 1.0  # Margen interno de aviso en puntos porcentuales
ZONA_PERU = timezone(timedelta(hours=-5))
MESES_ES = [
    "enero", "febrero", "marzo", "abril", "mayo", "junio",
    "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"
]


def _texto_o_no_indicado(valor: Any) -> str:
    if valor is None or (isinstance(valor, str) and valor.strip() in {"", "-", "—", "–"}):
        return "No indicado"
    return str(valor).strip()


def _numero_opt(valor: Any, nombre: str) -> Optional[float]:
    """Convierte entradas numéricas opcionales (soporta coma decimal) o devuelve None."""
    if valor is None or (isinstance(valor, str) and valor.strip() in {"", "-", "—", "–"}):
        return None
    if isinstance(valor, bool):
        raise ValueError(f"{nombre} debe ser numérico, no booleano.")
    try:
        num = float(str(valor).strip().replace(",", "."))
    except (TypeError, ValueError) as exc:
        raise ValueError(f"El valor de {nombre} debe ser numérico: {valor!r}.") from exc
    if not math.isfinite(num):
        raise ValueError(f"{nombre} debe contener un número finito.")
    return num


def _numero_req(valor: Any, nombre: str) -> float:
    """Convierte entradas numéricas obligatorias garantizando tipo float."""
    num = _numero_opt(valor, nombre)
    if num is None:
        raise ValueError(f"Falta el dato obligatorio en {nombre}. Si es fórmula en Excel, recalcula y guarda.")
    return num


def _es_marca_np(valor: Any) -> bool:
    """Reconoce NP, N.P., N/P o 'No plástico' sin confundirlos con guiones ni celdas vacías."""
    if not isinstance(valor, str):
        return False
    norm = unicodedata.normalize("NFKD", valor).upper()
    sin_acentos = "".join(c for c in norm if not unicodedata.combining(c))
    etiqueta = re.sub(r"[^A-Z0-9]", "", sin_acentos)
    return etiqueta in {"NP", "NOPLASTICO", "NOPLASTICA"}


def _interpretar_atterberg(valor: Any, celda: str) -> tuple[str, Optional[float]]:
    """Distingue estado NUMERICO, NP confirmado y AUSENTE."""
    if valor is None or (isinstance(valor, str) and valor.strip() in {"", "-", "—", "–"}):
        return "AUSENTE", None
    if _es_marca_np(valor):
        return "NP", None
    num = _numero_req(valor, celda)
    if num < 0.0:
        raise ValueError(f"{celda} no puede ser negativo.")
    return "NUMERICO", num


def _decimal(valor: Any) -> Decimal:
    d = Decimal(str(valor).strip().replace(",", "."))
    if not d.is_finite():
        raise ValueError("Se requiere un número finito.")
    return d


def redondear_2(valor: Any) -> Optional[Decimal]:
    """Redondeo decimal convencional; None conserva su significado."""
    return None if valor is None else _decimal(valor).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def _r2(valor: Any) -> Optional[float]:
    """Adaptador numérico para JSON, NumPy y Matplotlib."""
    d = redondear_2(valor)
    return None if d is None else float(d)


def _fracciones_2(p4, p200):
    if p4 is None or p200 is None:
        return {k: "—" for k in ("grava", "arena", "finos")}
    p4, p200 = redondear_2(p4), redondear_2(p200)
    return dict(grava=float(Decimal("100.00")-p4), arena=float(p4-p200), finos=float(p200))


def _fecha_peru() -> datetime:
    return datetime.now(ZONA_PERU)


def _slug(texto: Any) -> str:
    return re.sub(r"[^a-zA-Z0-9_-]+", "_", str(texto)).strip("_")[:65] or "muestra"


print("Directorio GEOCODE:", CARPETA_PROYECTO)

def _preparar_plasticidad(LL: Any, LP: Any, IP: Any, no_plastico: bool) -> tuple[Optional[float], Optional[float], Optional[float], bool]:
    np_ind = bool(no_plastico) or any(_es_marca_np(x) for x in (LL, LP, IP))
    ll, lp, ip = (_numero_opt(v, k) if not _es_marca_np(v) else None for v,k in ((LL,"LL"),(LP,"LP"),(IP,"IP")))
    if any(v is not None and v < 0 for v in (ll,lp,ip)):
        raise ValueError("LL, LP e IP no pueden ser negativos.")
    if np_ind:
        if lp is not None or ip is not None:
            raise ValueError("LP/IP numéricos incompatibles con NP confirmado.")
        return _r2(ll), None, None, True
    if ll is not None and lp is not None:
        diferencia = _decimal(ll) - _decimal(lp)
        if diferencia < 0:
            raise ValueError("LP no puede superar a LL.")
        if ip is not None and abs(_decimal(ip)-diferencia) > Decimal("0.20"):
            raise ValueError("IP no coincide con LL - LP.")
    if ll is not None and ip is not None and _decimal(ip) > _decimal(ll):
        raise ValueError("IP no puede superar a LL.")
    l, p, i = map(redondear_2, (ll,lp,ip))
    if l is not None and p is not None:
        i = l-p
    return tuple(None if v is None else float(v) for v in (l,p,i)) + (False,)
```

**Interpretación técnica.** Las utilidades se comparten entre módulos para que las comparaciones y la salida utilicen los mismos límites. `ROUND_HALF_UP` evita que un empate decimal se redondee de manera distinta según la representación binaria. Los indicadores de NP y las entradas ausentes se mantienen separados.

## 10. Código: entrada y granulometría

**Sección 2 del notebook — celda 4.** Recibe la ruta Excel y devuelve estructuras con la identidad de la muestra, datos de Atterberg, balance de masas, pasantes, fracciones, diámetros y coeficientes.

| Función | Entrada → salida |
|---|---|
| `_leer_celda_tamiz()` | Masa o pasante → estado y valor numérico |
| `leer_plantilla_excel()` | Archivo `.xlsx` → datos validados, fondo y balance de masas |
| `obtener_pasante()` | Abertura de referencia → porcentaje pasante medido |
| `interpolar_diametro()` | Curva y porcentaje → diámetro, o `None` |
| `estimar_d10_sucs()` | Curva y P200 → D10 estimado bajo condiciones restringidas |
| `preparar_base_sucs()` | Granulometría original → base de 75 mm, curva, coeficientes y notas |
| `calcular_granulometria()` | Lectura validada → datos granulométricos consolidados |

Las validaciones preceden al cálculo. Los registros `FALTANTE`, `NO_UTILIZADO` y `UTILIZADO` tienen consecuencias diferentes. La lectura del archivo no modifica las fórmulas ni guarda cambios en el Excel.

**Código fuente completo — celda Python 4** (índice del archivo, desde 0).

```python
def _leer_celda_tamiz(valor: Any, celda: str, es_porcentaje: bool) -> tuple[str, Optional[float]]:
    """Lee masa (g) o porcentaje pasante (%): '-' indica tamiz no utilizado."""
    if isinstance(valor, str) and valor.strip() in {"-", "—", "–"}:
        return "NO_UTILIZADO", None
    if valor is None or (isinstance(valor, str) and not valor.strip()):
        return "FALTANTE", None
    num = _numero_req(valor, celda)
    if -TOLERANCIA_CERO <= num < 0.0:
        num = 0.0
    if es_porcentaje:
        if 100.0 < num <= 100.0 + TOLERANCIA_CERO:
            num = 100.0
        if not 0.0 <= num <= 100.0:
            raise ValueError(f"{celda}: porcentaje pasante fuera de [0, 100]: {num}.")
    elif num < 0.0:
        raise ValueError(f"{celda}: la masa retenida no puede ser negativa ({num:g} g).")
    return "UTILIZADO", num


def leer_plantilla_excel(ruta_excel: str | Path) -> dict[str, Any]:
    """Lee datos administrativos, granulometría y límites de Atterberg desde 'Tamizado'."""
    ruta_excel = Path(ruta_excel)
    if not ruta_excel.is_file():
        raise FileNotFoundError(f"No se encontró el Excel: {ruta_excel}")

    wb = openpyxl.load_workbook(ruta_excel, data_only=True, read_only=True)
    try:
        if "Tamizado" not in wb.sheetnames:
            raise ValueError(f"No existe la hoja 'Tamizado'. Disponibles: {wb.sheetnames}")
        ws = wb["Tamizado"]

        proyecto = _texto_o_no_indicado(ws["B11"].value)
        solicitante = _texto_o_no_indicado(ws["B12"].value)
        ubicacion = _texto_o_no_indicado(ws["B13"].value)
        responsable = _texto_o_no_indicado(ws["E6"].value)
        calicata = _texto_o_no_indicado(ws["B14"].value)
        muestra = _texto_o_no_indicado(ws["D14"].value)
        if muestra == "No indicado":
            raise ValueError("Falta la identificación de muestra en D14.")
        prof = _numero_opt(ws["F14"].value, "F14")
        if prof is not None and prof < 0.0:
            raise ValueError("La profundidad en F14 no puede ser negativa.")

        filas_fondo = [
            f for f in range(19, 61)
            if str(ws[f"A{f}"].value or "").strip().upper() == "FONDO"
        ]
        if len(filas_fondo) != 1:
            raise ValueError("Se requiere exactamente una fila 'FONDO' en A19:A60.")
        fila_fondo = filas_fondo[0]

        granulometria: list[dict[str, Any]] = []
        for fila in range(19, fila_fondo):
            tamiz = ws[f"A{fila}"].value
            if tamiz is None or not str(tamiz).strip():
                raise ValueError(f"No se identificó el tamiz en A{fila}.")
            abertura = _numero_req(ws[f"B{fila}"].value, f"B{fila}")
            if abertura <= 0.0:
                raise ValueError(f"La abertura en B{fila} debe ser mayor que 0.")
            estado_pasa, pasa = _leer_celda_tamiz(ws[f"F{fila}"].value, f"F{fila}", es_porcentaje=True)
            estado_masa, masa = _leer_celda_tamiz(ws[f"C{fila}"].value, f"C{fila}", es_porcentaje=False)

            if estado_pasa == "UTILIZADO" and (estado_masa != "UTILIZADO" or masa is None):
                raise ValueError(f"Tamiz {tamiz}: tiene pasante en F{fila} sin masa válida en C{fila}.")
            if estado_pasa == "NO_UTILIZADO" and estado_masa == "UTILIZADO" and masa is not None and masa > TOLERANCIA_CERO:
                raise ValueError(f"Tamiz {tamiz}: tiene '-' en F{fila} pero registra {masa:g} g en C{fila}.")

            granulometria.append({
                "tamiz": _texto_o_no_indicado(tamiz),
                "abertura_num": abertura,
                "masa_retenida_g": masa,
                "porcentaje_pasa": pasa,
                "estado_pasante": estado_pasa,
                "fila_excel": fila,
            })

        estado_fondo, masa_fondo = _leer_celda_tamiz(ws[f"C{fila_fondo}"].value, f"C{fila_fondo} (FONDO)", False)
        if estado_fondo != "UTILIZADO" or masa_fondo is None:
            raise ValueError(f"Falta la masa del FONDO en C{fila_fondo}.")
        masa_tamices = sum(float(r["masa_retenida_g"]) for r in granulometria if r["masa_retenida_g"] is not None)
        masa_total = masa_tamices + masa_fondo
        if masa_total <= 0.0:
            raise ValueError("La suma de masas retenidas más FONDO debe ser mayor que cero.")
        pct_fondo = 100.0 * masa_fondo / masa_total

        estado_total, total_excel = _leer_celda_tamiz(ws[f"C{fila_fondo + 1}"].value, f"C{fila_fondo + 1}", False)
        if estado_total == "UTILIZADO" and total_excel is not None and abs(total_excel - masa_total) > max(0.05, masa_total * 1e-5):
            raise ValueError(f"Total en C{fila_fondo + 1} ({total_excel:g} g) != tamices + fondo ({masa_total:g} g).")

        acumulado = 0.0
        for r in granulometria:
            if r["estado_pasante"] != "UTILIZADO" or r["porcentaje_pasa"] is None or r["masa_retenida_g"] is None:
                continue
            acumulado += float(r["masa_retenida_g"])
            pasante_calc = max(0.0, 100.0 * (1.0 - acumulado / masa_total))
            if abs(pasante_calc - float(r["porcentaje_pasa"])) > 0.06:
                raise ValueError(
                    f"F{r['fila_excel']} ({r['tamiz']}): Excel ({r['porcentaje_pasa']:.2f} %) "
                    f"no coincide con masas ({pasante_calc:.2f} %). Recalcula y guarda el Excel."
                )

        fila_200 = [r for r in granulometria if abs(float(r["abertura_num"]) - 0.075) < 0.002]
        if len(fila_200) != 1:
            raise ValueError("Se requiere el tamiz N.º 200 (0.075 mm).")
        p200_val = fila_200[0]["porcentaje_pasa"]
        if fila_200[0]["estado_pasante"] == "UTILIZADO" and p200_val is not None and abs(float(p200_val) - pct_fondo) > 0.06:
            raise ValueError("El pasante N.º 200 no coincide con el porcentaje del FONDO.")

        for col, esperado in (("D", pct_fondo), ("E", 100.0), ("F", 0.0)):
            est_c, val_c = _leer_celda_tamiz(ws[f"{col}{fila_fondo}"].value, f"{col}{fila_fondo}", False)
            if est_c == "UTILIZADO" and val_c is not None and abs(val_c - esperado) > 0.06:
                raise ValueError(f"{col}{fila_fondo} (FONDO): esperado {esperado:.2f} %, obtenido {val_c:.2f} %.")

        for ant, act in zip(granulometria, granulometria[1:]):
            if float(act["abertura_num"]) >= float(ant["abertura_num"]):
                raise ValueError(f"Las aberturas de B19:B{fila_fondo - 1} deben descender.")
        faltantes = [r for r in granulometria if r["estado_pasante"] == "FALTANTE"]
        if faltantes:
            celdas = ", ".join(f"F{r['fila_excel']} ({r['tamiz']})" for r in faltantes)
            raise ValueError(f"Pasantes vacíos en {celdas}. Usa '-' si el tamiz no se empleó.")
        usados = [r for r in granulometria if r["estado_pasante"] == "UTILIZADO" and r["porcentaje_pasa"] is not None]
        if len(usados) < 2:
            raise ValueError("Se requieren al menos dos tamices utilizados.")
        for ant, act in zip(usados, usados[1:]):
            if float(act["porcentaje_pasa"]) > float(ant["porcentaje_pasa"]) + 1e-7:
                raise ValueError(f"Granulometría no monótona entre filas {ant['fila_excel']} y {act['fila_excel']}.")

        def buscar_fila_atterberg(texto_obj: str) -> int:
            coinciden = [
                f for f in range(fila_fondo + 1, fila_fondo + 35)
                if texto_obj in str(ws[f"A{f}"].value or "").strip().upper().translate(str.maketrans("ÁÉÍÓÚ", "AEIOU"))
            ]
            if len(coinciden) != 1:
                raise ValueError(f"No se encontró etiqueta única '{texto_obj}' en Atterberg.")
            return coinciden[0]

        fila_ll = buscar_fila_atterberg("LIMITE LIQUIDO")
        fila_lp = buscar_fila_atterberg("LIMITE PLASTICO")
        estado_ll, ll = _interpretar_atterberg(ws[f"C{fila_ll}"].value, f"C{fila_ll} (LL)")
        estado_lp, lp = _interpretar_atterberg(ws[f"C{fila_lp}"].value, f"C{fila_lp} (LP)")

        if estado_ll == "NUMERICO" and estado_lp == "NUMERICO" and ll is not None and lp is not None:
            if lp > ll:
                raise ValueError("LP no puede ser mayor que LL.")
            estado_att, ip = "NUMERICO", None
        elif estado_ll == "NUMERICO" and estado_lp == "NP":
            estado_att, ip = "NP_CON_LL", None
        elif estado_ll == "NP" and estado_lp == "NP":
            estado_att, ip = "NP", None
        elif estado_ll == "AUSENTE" and estado_lp == "AUSENTE":
            estado_att, ip = "AUSENTE", None
        else:
            raise ValueError(f"LL (C{fila_ll}) y LP (C{fila_lp}) incompatibles: {estado_ll}/{estado_lp}.")

        es_np = estado_att in ("NP", "NP_CON_LL")
        originales_att = {"LL": ll, "LP": lp, "IP": float(_decimal(ll)-_decimal(lp)) if ll is not None and lp is not None else None}
        ll, lp, ip, es_np = _preparar_plasticidad(ll, lp, ip, es_np)
        return {
            "muestra": {
                "proyecto": proyecto,
                "solicitante": solicitante,
                "responsable": responsable,
                "ubicacion": ubicacion,
                "calicata": calicata,
                "id": muestra,
                "profundidad_m": prof,
                "profundidad_texto": "No indicado" if prof is None else f"{prof:g}",
                "archivo_origen": ruta_excel.name,
            },
            "granulometria": granulometria,
            "fondo": {
                "tamiz": "FONDO", "abertura_num": 0.0,
                "masa_retenida_g": masa_fondo,
                "porcentaje_retenido": pct_fondo,
                "porcentaje_retenido_acumulado": 100.0,
                "porcentaje_pasa": 0.0,
                "fila_excel": fila_fondo,
            },
            "balance_masas": {
                "masa_total_g": masa_total,
                "masa_tamices_g": masa_tamices,
                "masa_fondo_g": masa_fondo,
                "porcentaje_fondo": pct_fondo,
                "total_excel_g": total_excel if estado_total == "UTILIZADO" else None,
                "verificado": True,
            },
            "atterberg": {
                "estado": estado_att,
                "estado_ll": estado_ll,
                "estado_lp": estado_lp,
                "es_np": es_np,
                "originales": originales_att,
                "ll_num": ll,
                "lp_num": lp,
                "ip_num": ip,
                "ip_para_clasificacion": 0.0 if es_np else ip,
                "ll": "NP" if estado_ll == "NP" else ("No indicado" if ll is None else f"{ll:.2f}"),
                "lp": "NP" if estado_lp == "NP" else ("No indicado" if lp is None else f"{lp:.2f}"),
                "ip": "NP" if es_np else ("No indicado" if ip is None else f"{ip:.2f}"),
            },
        }
    finally:
        wb.close()


def obtener_pasante(filas: list[dict[str, Any]], abertura_obj: float, tolerancia: float = 0.003) -> float:
    coincidentes = [r for r in filas if abs(float(r["abertura_num"]) - abertura_obj) < tolerancia]
    if len(coincidentes) != 1:
        raise ValueError(f"Se esperaba exactamente un tamiz de {abertura_obj} mm.")
    dato = coincidentes[0]
    if dato["estado_pasante"] != "UTILIZADO" or dato["porcentaje_pasa"] is None:
        raise ValueError(f"Tamiz obligatorio {dato['tamiz']} ({abertura_obj} mm) sin porcentaje pasante.")
    return float(dato["porcentaje_pasa"])


def interpolar_diametro(filas: list[dict[str, Any]], porcentaje_obj: float) -> Optional[float]:
    """Interpolación semilogarítmica (log10) sin extrapolación."""
    ordenadas = sorted(
        (r for r in filas if r["estado_pasante"] == "UTILIZADO" and r["porcentaje_pasa"] is not None and float(r["abertura_num"]) > 0.0),
        key=lambda r: float(r["abertura_num"]),
    )
    if not ordenadas:
        return None
    exactos = [r for r in ordenadas if abs(float(r["porcentaje_pasa"]) - porcentaje_obj) <= 1e-10]
    if len(exactos) > 1:
        return None
    if len(exactos) == 1:
        return float(exactos[0]["abertura_num"])
    for a, b in zip(ordenadas, ordenadas[1:]):
        pa, pb = float(a["porcentaje_pasa"]), float(b["porcentaje_pasa"])
        da, db = float(a["abertura_num"]), float(b["abertura_num"])
        if pa < porcentaje_obj < pb:
            frac = (porcentaje_obj - pa) / (pb - pa)
            return 10.0 ** (math.log10(da) + frac * math.log10(db / da))
    return None


def estimar_d10_sucs(filas: list[dict[str, Any]], p200: float) -> Optional[float]:
    """Extrapolación semilogarítmica local para D10 solo cuando 10 < P200 <= 12."""
    if not 10.0 < p200 <= 12.0:
        return None
    puntos = sorted(
        (float(r["abertura_num"]), float(r["porcentaje_pasa"])) for r in filas
        if r["estado_pasante"] == "UTILIZADO" and r["porcentaje_pasa"] is not None and float(r["abertura_num"]) > 0.0
    )
    if len(puntos) < 2:
        return None
    (d1, p1), (d2, p2) = puntos[:2]
    if not (abs(d1 - 0.075) < 0.003 and 10.0 < p1 <= 12.0 + 1e-9 and d2 > d1 and p2 > p1):
        return None
    log_d = math.log10(d1) + (10.0 - p1) / (p2 - p1) * math.log10(d2 / d1)
    if not math.isfinite(log_d) or log_d < math.log10(d1) - 1.0:
        return None
    d10 = 10.0 ** log_d
    return d10 if math.isfinite(d10) and 0.0 < d10 < d1 else None


def preparar_base_sucs(filas: list[dict[str, Any]], p4: float, p200: float, coef_original: dict[str, Optional[float]]) -> dict[str, Any]:
    """Normaliza la fracción pasante de 75 mm (ASTM D2487) y define notas de coeficientes SUCS."""
    usados = [r for r in filas if r["estado_pasante"] == "UTILIZADO" and r["porcentaje_pasa"] is not None]
    tres = [r for r in usados if abs(float(r["abertura_num"]) - 75.0) <= 0.003]
    if len(tres) > 1:
        raise ValueError("Existe más de un tamiz de 3 pulgadas utilizado.")

    p75: Optional[float] = float(tres[0]["porcentaje_pasa"]) if tres else None
    if p75 is None and any(float(r["abertura_num"]) < 75.0 and float(r["porcentaje_pasa"]) == 100.0 for r in usados):
        p75 = 100.0

    filas_base = [{**r, "porcentaje_pasa": _r2(r["porcentaje_pasa"])} for r in usados]
    base: dict[str, Any] = {
        "P75": p75, "P4": _r2(p4), "P200": _r2(p200),
        "P4_original": p4, "P200_original": p200,
        "normalizada": False, "verificada": p75 is not None,
        "coeficientes": dict(coef_original), "aviso": None,
    }

    if p75 is None:
        base["aviso"] = "No se pudo verificar el pasante de 3 pulgadas: confirmar base SUCS."
    elif p75 <= 0.0:
        base.update(P4=None, P200=None, coeficientes={k: None for k in coef_original},
                    aviso="No existe fracción pasante de 3 pulgadas para clasificar por SUCS.")
    elif p75 < 100.0:
        if p4 > p75 or p200 > p75:
            raise ValueError("Los pasantes N.º 4 y 200 no pueden superar el pasante de 3 pulgadas.")
        factor = Decimal("100") / _decimal(p75)
        filas_base = [
            {**r, "porcentaje_pasa": _r2(min(Decimal("100"), _decimal(r["porcentaje_pasa"]) * factor))}
            for r in usados if float(r["abertura_num"]) <= 75.003
        ]
        d10, d30, d60 = [interpolar_diametro(filas_base, x) for x in (10.0, 30.0, 60.0)]
        cu = d60 / d10 if (d10 is not None and d60 is not None and d10 > 0.0) else None
        cc = (d30 ** 2) / (d10 * d60) if (d10 is not None and d30 is not None and d60 is not None and d10 > 0.0) else None
        p200_norm = _r2(min(Decimal("100"), _decimal(p200) * factor))
        base.update(
            P4=_r2(min(Decimal("100"), _decimal(p4) * factor)), P200=p200_norm, normalizada=True,
            P4_original=float(_decimal(p4)*factor), P200_original=float(_decimal(p200)*factor),
            coeficientes=dict(d10=d10, d30=d30, d60=d60, cu=cu, cc=cc),
            aviso=f"Base SUCS normalizada al pasante de 3 pulgadas ({p75:.2f} %).",
        )

    base["puntos_curva"] = [
        {"diametro": float(r["abertura_num"]), "pasante": float(r["porcentaje_pasa"]), "tamiz": r.get("tamiz", f"{r['abertura_num']:g} mm")}
        for r in sorted(filas_base, key=lambda f: float(f["abertura_num"]), reverse=True) if float(r["abertura_num"]) > 0.0
    ]

    p4s: Optional[float] = base["P4"]
    p200s: Optional[float] = base["P200"]
    c: dict[str, Optional[float]] = base["coeficientes"]
    base["coeficientes_estimados"] = False
    base["nota_coeficientes"] = ""
    es_suelo_grueso = p200s is not None and p200s < 50.0

    if p200s is None:
        base["estado_coeficientes"] = "PENDIENTE"
    elif p200s > 12.0:
        c.update(cu=None, cc=None)
        base["estado_coeficientes"] = "NO_APLICA"
        if es_suelo_grueso:
            base["nota_coeficientes"] = "Finos > 12 %: Cu y Cc no aplican."
    else:
        if c["d10"] is None:
            d10_est = estimar_d10_sucs(filas_base, p200s)
            d30_v, d60_v = c["d30"], c["d60"]
            if d10_est is not None and d30_v is not None and d60_v is not None:
                c.update(d10=d10_est, cu=d60_v / d10_est, cc=(d30_v ** 2) / (d10_est * d60_v))
                base["coeficientes_estimados"] = True
        base["estado_coeficientes"] = (
            "ESTIMADOS" if base["coeficientes_estimados"]
            else "CALCULADOS" if (c["cu"] is not None and c["cc"] is not None)
            else "PENDIENTE"
        )
        if es_suelo_grueso:
            if 5.0 <= p200s <= 12.0:
                nota = "Finos [5 % – 12 %]: Cu y Cc aplican y aplica la carta de plasticidad."
                if base["coeficientes_estimados"]:
                    nota += " (* D10 extrapolado; Cu y Cc estimados)."
                base["nota_coeficientes"] = nota
            elif base["estado_coeficientes"] == "PENDIENTE":
                base["nota_coeficientes"] = "Cu y Cc pendientes: datos insuficientes."

    base["fracciones"] = _fracciones_2(p4s,p200s)
    # Registro de cruces de intervalos ocasionados por el redondeo de porcentajes.
    if p200s is not None:
        def tramo(f):
            return 0 if f < 5 else 1 if f <= 12 else 2 if f < 50 else 3
        orig = base["P200_original"]
        if tramo(orig) != tramo(p200s):
            base["aviso"] = " ".join(filter(None, [base["aviso"], f"Redondeo de finos ({orig:.6g} a {p200s:.2f} %) cambia intervalo SUCS."]))
            base["frontera_redondeo"] = True
        else:
            base["frontera_redondeo"] = False
    return base


def calcular_granulometria(lectura: dict[str, Any]) -> dict[str, Any]:
    filas = lectura["granulometria"]
    p4 = obtener_pasante(filas, 4.75)
    p10 = obtener_pasante(filas, 2.00)
    p40 = obtener_pasante(filas, 0.425)
    p200 = obtener_pasante(filas, 0.075)

    pasantes_originales = {"P4":p4,"P10":p10,"P40":p40,"P200":p200}
    filas_dec = [{**r, "porcentaje_pasa": _r2(r["porcentaje_pasa"])} for r in filas]
    d10, d30, d60 = [interpolar_diametro(filas_dec, k) for k in (10.0, 30.0, 60.0)]
    cu = None if (_r2(p200) > 12.0 or d10 is None or d60 is None or d10 <= 0.0) else d60 / d10
    cc = None if (_r2(p200) > 12.0 or d10 is None or d30 is None or d60 is None or d10 <= 0.0) else (d30 ** 2) / (d10 * d60)
    coef: dict[str, Optional[float]] = {"d10": d10, "d30": d30, "d60": d60, "cu": cu, "cc": cc}

    return {
        "base_sucs": preparar_base_sucs(filas, p4, p200, coef),
        "pasantes_originales": pasantes_originales,
        "pasantes": {k:_r2(v) for k,v in pasantes_originales.items()},
        "fracciones": _fracciones_2(p4,p200),
        "coeficientes": coef,
        "tabla_granulometrica": [
            {
                "tamiz": r["tamiz"], "abertura": f"{r['abertura_num']:g}",
                "abertura_num": r["abertura_num"], "masa_retenida_g": r["masa_retenida_g"],
                "pct_pasa": "-" if r["estado_pasante"] == "NO_UTILIZADO" else f"{redondear_2(r['porcentaje_pasa']):.2f}",
                "pct_pasa_original": r["porcentaje_pasa"], "pct_pasa_num": _r2(r["porcentaje_pasa"]), "estado_pasante": r["estado_pasante"],
            }
            for r in filas
        ] + [{
            "tamiz": "FONDO", "abertura": "—", "abertura_num": 0.0,
            "masa_retenida_g": lectura["fondo"]["masa_retenida_g"],
            "pct_pasa": "0.00", "pct_pasa_num": 0.0, "estado_pasante": "FONDO",
        }],
        "fondo": lectura["fondo"],
        "balance_masas": lectura["balance_masas"],
        "granulometria": {
            "valida": True,
            "tamices_utilizados": sum(r["estado_pasante"] == "UTILIZADO" for r in filas),
            "tamices_no_utilizados": [r["tamiz"] for r in filas if r["estado_pasante"] == "NO_UTILIZADO"],
        },
    }
```

**Interpretación geotécnica.** La fracción gruesa se evalúa con la base SUCS y la curva se construye sobre la misma escala de porcentajes. El fondo se excluye de las interpolaciones. La estimación de D10, cuando se permite, se conserva en el diccionario `base_sucs` junto con el indicador `coeficientes_estimados`; no se transforma en un punto de ensayo.

## 11. Código: clasificación SUCS y AASHTO

**Sección 3 del notebook — celda 6.** Evalúa los árboles de decisión, determina la naturaleza de los finos, controla las líneas A y U, compone símbolos duales y calcula el grupo e índice de grupo AASHTO.

| Función / constante | Responsabilidad |
|---|---|
| `NOMBRES_SUCS` | Descripciones de los símbolos de grupo |
| `calcular_linea_a()`, `calcular_linea_u()` | Evaluación decimal de las líneas de referencia |
| `_tolerancia_a()` | Validación del margen académico |
| `_grupo_finos()` | Clase de finos inorgánicos según LL, IP, NP y tolerancia A |
| `_evaluar_casagrande()` | Distancias, frontera, control U y grupo estricto |
| `_alternativas_finos()` | Sensibilidad ante variaciones de LL o IP |
| `clasificar_sucs()` | Símbolo, nombre, estado, advertencias y parámetros |
| `_entero_aashto()` | Redondeo entero convencional |
| `calcular_indice_grupo()` | IG final y valor bruto |
| `clasificar_aashto()` | Grupo, índice, estado y parámetros de decisión |

El resultado de SUCS no es solo una cadena de texto: conserva un diccionario que permite auditar la decisión. El modo estricto se obtiene con `tolerancia_linea_a=0`, sin modificar las ecuaciones ni los límites de plasticidad.

**Código fuente completo — celda Python 6** (índice del archivo, desde 0).

```python
NOMBRES_SUCS = {
    "GW": "Grava bien gradada", "GP": "Grava pobremente gradada",
    "SW": "Arena bien gradada", "SP": "Arena pobremente gradada",
    "GM": "Grava limosa", "GC": "Grava arcillosa",
    "SM": "Arena limosa", "SC": "Arena arcillosa",
    "GW-GM": "Grava bien gradada con limo", "GW-GC": "Grava bien gradada con arcilla",
    "GP-GM": "Grava pobremente gradada con limo", "GP-GC": "Grava pobremente gradada con arcilla",
    "SW-SM": "Arena bien gradada con limo", "SW-SC": "Arena bien gradada con arcilla",
    "SP-SM": "Arena pobremente gradada con limo", "SP-SC": "Arena pobremente gradada con arcilla",
    "GC-GM": "Grava limosa arcillosa (finos CL-ML)", "SC-SM": "Arena limosa arcillosa (finos CL-ML)",
    "CL": "Arcilla de baja plasticidad", "ML": "Limo de baja plasticidad",
    "CL-ML": "Arcilla limosa de baja plasticidad",
    "CH": "Arcilla de alta plasticidad", "MH": "Limo de alta plasticidad",
    "OL": "Suelo fino orgánico de baja plasticidad", "OH": "Suelo fino orgánico de alta plasticidad",
    "Pt": "Turba / suelo altamente orgánico",
}

EPS_SUCS = 1e-9
LL_A4 = 20.0 + 4.0 / 0.73
LL_U_VERTICAL = 16.0
IP_U_UNION = 0.9 * (LL_U_VERTICAL - 8.0)


def calcular_linea_a(ll: float) -> float:
    return _r2(max(Decimal("4.00"), Decimal("0.73") * (redondear_2(ll) - Decimal("20.00"))))


def calcular_linea_u(ll: float) -> float:
    return _r2(Decimal("0.90") * (redondear_2(ll) - Decimal("8.00")))


def _tolerancia_a(tolerancia=None):
    t = redondear_2(TOLERANCIA_LINEA_A if tolerancia is None else tolerancia)
    if t < 0:
        raise ValueError("Tolerancia de A debe ser no negativa.")
    return t


def _grupo_finos(ll, ip, np_flag, tolerancia=None):
    if np_flag:
        return "MH" if ll is not None and redondear_2(ll) >= 50 else "ML"
    if ll is None or ip is None:
        return None
    l, i = redondear_2(ll), redondear_2(ip)
    delta = i - redondear_2(calcular_linea_a(l))
    # Igualdad incluida; tolerancia académica solo en el lado limoso de A.
    arcilloso = delta >= -_tolerancia_a(tolerancia)
    if l < 50:
        if i < 4 or not arcilloso:
            return "ML"
        return "CL-ML" if i <= 7 else "CL"
    return "CH" if arcilloso else "MH"


def _evaluar_casagrande(ll, ip, np_flag, margen=1.0, tolerancia=None):
    t = _tolerancia_a(tolerancia)
    l, i = redondear_2(ll), redondear_2(ip)
    m = redondear_2(margen)
    a = calcular_linea_a(l) if l is not None else None
    u = calcular_linea_u(l) if l is not None and l >= 16 else None
    d = dict(linea_A=a, linea_U=u, delta_A=None, delta_U=None, tramo_U=None,
             fuera_U=False, cerca_A=False, cerca_U=False, cerca_LL50=False,
             cerca_IP4=False, cerca_IP7=False, margen_frontera=float(m),
             tolerancia_linea_A=float(t), sobre_A=False, aplica_tolerancia_A=False,
             grupo_finos_estricto=_grupo_finos(ll,ip,np_flag,0))
    if np_flag or l is None or i is None:
        return d
    da = i - redondear_2(a)
    if i <= Decimal("7.20"):
        tramo, du = "vertical", Decimal("16.00")-l
    else:
        tramo, du = "inclinado", i-redondear_2(calcular_linea_u(l))
    d.update(delta_A=float(da), delta_U=float(du), tramo_U=tramo,
             fuera_U=du>0, cerca_U=abs(du)<=m, cerca_A=abs(da)<=m,
             sobre_A=da==0, cerca_LL50=abs(l-50)<=m,
             cerca_IP4=l<50 and abs(i-4)<=m and da>=-m,
             cerca_IP7=l<50 and abs(i-7)<=m and da>=-m,
             aplica_tolerancia_A=_grupo_finos(ll,ip,False,t)!=d["grupo_finos_estricto"])
    return d


def _alternativas_finos(ll, ip, np_flag, margen, tolerancia=None):
    if np_flag or ll is None or ip is None:
        return []
    l,i,m=map(redondear_2,(ll,ip,margen))
    base=_grupo_finos(l,i,False,tolerancia)
    estricto=_grupo_finos(l,i,False,0)
    candidatos={estricto} if estricto!=base else set()
    if m>0:
        for lv,iv in ((l-m,i),(l+m,i),(l,i-m),(l,i+m)):
            if 0<=iv<=lv and not _evaluar_casagrande(lv,iv,False,m,tolerancia)["fuera_U"]:
                candidatos.add(_grupo_finos(lv,iv,False,tolerancia))
    return sorted(g for g in candidatos if g is not None and g!=base)


def clasificar_sucs(
    P4: Any = None, P200: Any = None, LL: Any = None, LP: Any = None, IP: Any = None,
    Cu: Any = None, Cc: Any = None, no_plastico: bool = False,
    relacion_LL_secado: Any = None, es_turba: bool = False, margen_frontera: Any = 1.0, tolerancia_linea_a: Any = None,
) -> dict[str, Any]:
    pasos: list[str] = []
    avisos: list[str] = []
    margen = _numero_req(margen_frontera, "margen_frontera")
    if margen < 0.0:
        raise ValueError("El margen de frontera debe ser no negativo.")
    resultado: dict[str, Any] = {
        "estado": "INCOMPLETA", "simbolo": None, "nombre": None,
        "pasos": pasos, "advertencias": avisos, "alternativas": [],
        "datos_calculados": {}, "advertencias_casagrande": [],
    }

    if es_turba:
        resultado.update(estado="OK", simbolo="Pt", nombre=NOMBRES_SUCS["Pt"])
        return resultado

    p4, p200 = _numero_opt(P4, "P4"), _numero_opt(P200, "P200")
    if p4 is None or p200 is None:
        avisos.append("Faltan P4 o P200.")
        return resultado
    if not (0.0 <= p200 <= p4 <= 100.0):
        raise ValueError("Debe cumplirse 0 <= P200 <= P4 <= 100.")

    ll, lp, ip, np_flag = _preparar_plasticidad(LL, LP, IP, no_plastico)
    cu, cc = _numero_opt(Cu, "Cu"), _numero_opt(Cc, "Cc")
    relacion = _numero_opt(relacion_LL_secado, "relacion_LL_secado")
    if (cu is not None and cu <= 0.0) or (cc is not None and cc <= 0.0) or (relacion is not None and relacion <= 0.0):
        raise ValueError("Cu, Cc y relacion_LL_secado deben ser positivos.")

    p4_original, p200_original = p4, p200
    p4, p200 = _r2(p4), _r2(p200)
    frac = _fracciones_2(p4,p200)
    grava, arena = frac["grava"], frac["arena"]
    finos = _grupo_finos(ll, ip, np_flag, tolerancia_linea_a)
    diag = _evaluar_casagrande(ll, ip, np_flag, margen, tolerancia_linea_a)
    usa_carta = p200 >= 5.0

    resultado["datos_calculados"] = {
        "P4": p4, "P200": p200, "%_grava": grava, "%_arena": arena, "%_finos": p200,
        "LL": ll, "LP": lp, "IP": ip, "NP": np_flag, "Cu": cu, "Cc": cc,
        "grupo_finos": finos, "usa_carta": usa_carta, "P4_original": p4_original, "P200_original": p200_original, **diag,
    }

    if usa_carta:
        notas: list[str] = resultado["advertencias_casagrande"]
        if diag["fuera_U"]:
            notas.append("Punto fuera del límite empírico U: verificar ensayo (símbolo provisional).")
        elif diag["cerca_U"]:
            notas.append("Punto próximo a la línea U: verificar coherencia.")
        if diag["aplica_tolerancia_A"]:
            notas.append(f"Criterio académico A: ΔIP={diag['delta_A']:+.2f}; margen {diag['tolerancia_linea_A']:.2f} pp (no ASTM).")
        elif diag["sobre_A"]:
            notas.append("Punto sobre línea A (igualdad incluida).")
        elif diag["cerca_A"]:
            notas.append("Punto próximo a la línea A.")
        if diag["cerca_LL50"]:
            notas.append("LL próximo a 50 % (frontera L/H).")
        if diag["cerca_IP4"] or diag["cerca_IP7"]:
            notas.append("Punto próximo a umbral IP=4 o IP=7 (zona CL-ML).")
        avisos.extend(notas)

    alt_finos = _alternativas_finos(ll, ip, np_flag, margen, tolerancia_linea_a) if (usa_carta and not diag["fuera_U"]) else []
    principal = "G" if grava > arena else "S"
    letra_grad = ""

    def traducir_finos(g: str) -> str:
        if p200 >= 50.0:
            return g
        if p200 > 12.0:
            return f"{principal}C-{principal}M" if g == "CL-ML" else f"{principal}{'C' if g in {'CL', 'CH'} else 'M'}"
        return f"{principal}{letra_grad}-{principal}{'C' if g in {'CL', 'CH', 'CL-ML'} else 'M'}"

    def finalizar(simbolo: str) -> dict[str, Any]:
        estado = "REVISION" if (usa_carta and diag["fuera_U"]) else "OK"
        if usa_carta and simbolo not in {"OL", "OH"} and diag["aplica_tolerancia_A"]:
            estricto = traducir_finos(diag["grupo_finos_estricto"])
            resultado["simbolo_estricto"] = estricto
            if estricto != simbolo:
                estado = "REVISION"
                avisos.append(f"Sin tolerancia A: {estricto}.")
        if resultado.get("gradacion_cambia_redondeo"):
            estado = "REVISION"
        resultado.update(estado=estado, simbolo=simbolo, nombre=NOMBRES_SUCS[simbolo])
        if usa_carta and simbolo not in {"OL", "OH"}:
            resultado["alternativas"] = sorted({traducir_finos(g) for g in alt_finos} - {simbolo})
        return resultado

    if p200 >= 50.0:
        if relacion is not None and relacion < 0.75:
            if ll is None:
                avisos.append("Sospecha de organicidad, pero falta LL para OL/OH.")
                return resultado
            return finalizar("OL" if ll < 50.0 else "OH")
        if finos is None:
            avisos.append("Faltan LL e IP (o NP) para clasificar el suelo fino.")
            return resultado
        return finalizar(finos)

    if relacion is not None and relacion < 0.75:
        resultado["estado"] = "REVISION"
        avisos.append("Criterio orgánico OL/OH no aplica automáticamente a suelos gruesos.")
        return resultado

    if p200 > 12.0:
        if finos is None:
            avisos.append("Faltan LL e IP (o NP) para clasificar finos (>12 %).")
            return resultado
        if finos == "CL-ML":
            return finalizar("GC-GM" if principal == "G" else "SC-SM")
        return finalizar(principal + ("C" if finos in {"CL", "CH"} else "M"))

    if cu is None or cc is None:
        avisos.append("Faltan Cu/Cc para evaluar gradación W/P.")
        return resultado
    umbral = 4 if principal == "G" else 6
    cu2, cc2 = redondear_2(cu), redondear_2(cc)
    bien_gradado = cu2 >= umbral and 1 <= cc2 <= 3
    original = cu >= umbral and 1.0 <= cc <= 3.0
    resultado["datos_calculados"].update(Cu_decision=float(cu2), Cc_decision=float(cc2))
    resultado["gradacion_cambia_redondeo"] = bool(original != bien_gradado)
    if original != bien_gradado:
        avisos.append("Redondeo de Cu/Cc cambia W/P; verificar gradación.")
    letra_grad = "W" if bien_gradado else "P"

    if p200 < 5.0:
        return finalizar(principal + letra_grad)

    if finos is None:
        avisos.append("Faltan LL e IP (o NP) para el símbolo dual.")
        return resultado
    sufijo = "C" if finos in {"CL", "CH", "CL-ML"} else "M"
    return finalizar(f"{principal}{letra_grad}-{principal}{sufijo}")


def _entero_aashto(valor: float) -> int:
    return int(Decimal(str(valor)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def calcular_indice_grupo(grupo: str, P200: float, LL: Optional[float] = None, IP: Optional[float] = None, es_np: bool = False) -> tuple[Optional[int], Optional[float]]:
    if grupo == "A-8":
        return None, None
    if grupo in ("A-1-a", "A-1-b", "A-3", "A-2-4", "A-2-5") or es_np:
        return 0, 0.0
    if LL is None or IP is None:
        raise ValueError("Se requieren LL e IP para calcular IG.")
    f = Decimal(_entero_aashto(P200))
    ll_d, ip_d = Decimal(str(LL)), Decimal(str(IP))
    term_plast = Decimal("0.01") * (f - 15) * (ip_d - 10)
    if grupo in ("A-2-6", "A-2-7"):
        ig_bruto = term_plast
    else:
        ig_bruto = (f - 35) * (Decimal("0.2") + Decimal("0.005") * (ll_d - 40)) + term_plast
    return _entero_aashto(max(Decimal(0), ig_bruto)), float(ig_bruto)


def clasificar_aashto(P10: Any = None, P40: Any = None, P200: Any = None, LL: Any = None, LP: Any = None, IP: Any = None, NP: bool = False, es_a8: bool = False) -> dict[str, Any]:
    resultado: dict[str, Any] = {"estado": "INCOMPLETA", "grupo": None, "IG": None, "clasificacion": None, "pasos": [], "datos": {}, "advertencias": []}
    if es_a8:
        resultado.update(estado="OK", grupo="A-8", clasificacion="A-8 (IG no aplica)")
        return resultado

    p10, p40 = _numero_opt(P10, "P10"), _numero_opt(P40, "P40")
    p200 = _numero_req(P200, "P200")
    if any(p is not None and not 0.0 <= p <= 100.0 for p in (p10, p40, p200)):
        raise ValueError("P10, P40 y P200 deben estar entre 0 y 100 %.")
    if (p10 is not None and p40 is not None and p40 > p10) or (p40 is not None and p200 > p40) or (p10 is not None and p200 > p10):
        raise ValueError("Pasantes incoherentes: debe cumplirse P200 <= P40 <= P10.")
    np_ind = bool(NP) or any(_es_marca_np(v) for v in (LL,LP,IP))
    if np_ind and not _es_marca_np(IP) and _numero_opt(IP,"IP")==0:
        IP=None
    ll,lp,ip,np_conf = _preparar_plasticidad(LL,LP,IP,NP)
    if np_conf:
        ip=0.0
    p10,p40,p200=map(_r2,(p10,p40,p200))

    p10_c = _entero_aashto(p10) if p10 is not None else None
    p40_c = _entero_aashto(p40) if p40 is not None else None
    p200_c = _entero_aashto(p200)
    ll_c = _entero_aashto(ll) if ll is not None else None
    ip_c = _entero_aashto(ip) if ip is not None else None

    if p200_c <= 35:
        if p10_c is None or p40_c is None or ip_c is None:
            resultado["advertencias"].append("Faltan P10, P40 o IP/NP.")
            return resultado
        if p10_c <= 50 and p40_c <= 30 and p200_c <= 15 and ip_c <= 6:
            grupo = "A-1-a"
        elif p40_c <= 50 and p200_c <= 25 and ip_c <= 6:
            grupo = "A-1-b"
        elif p40_c >= 51 and p200_c <= 10 and np_conf:
            grupo = "A-3"
        else:
            if ll_c is None:
                resultado["advertencias"].append("Falta LL para A-2.")
                return resultado
            grupo = ("A-2-4" if ll_c <= 40 else "A-2-5") if ip_c <= 10 else ("A-2-6" if ll_c <= 40 else "A-2-7")
    else:
        if ll_c is None or ip_c is None:
            resultado["advertencias"].append("Faltan LL e IP/NP para grupos A-4..A-7.")
            return resultado
        if ip_c <= 10:
            grupo = "A-4" if ll_c <= 40 else "A-5"
        elif ll_c <= 40:
            grupo = "A-6"
        else:
            grupo = "A-7-5" if ip_c <= ll_c - 30 else "A-7-6"

    ig, bruto = calcular_indice_grupo(grupo, p200_c, ll_c, ip_c, np_conf)
    resultado["datos"] = {"P10": p10, "P40": p40, "P200": p200, "LL": ll, "LP": lp, "IP": ip, "NP": np_conf, "IG_sin_redondear": bruto, "P10_decision": p10_c, "P40_decision": p40_c, "P200_decision": p200_c, "LL_decision": ll_c, "IP_decision": ip_c}
    resultado.update(estado="OK", grupo=grupo, IG=ig, clasificacion=f"{grupo}({ig})")
    return resultado
```

**Interpretación geotécnica.** Los suelos con 5–12 % de finos combinan información granulométrica y plasticidad; los suelos con más de 12 % de finos no dependen de Cu/Cc para SUCS. Las alternativas de sensibilidad no sustituyen al símbolo principal. La clasificación AASHTO se mantiene independiente de la base normalizada SUCS.

## 12. Código: figuras vectoriales

**Sección 4 del notebook — celda 8.** Genera figuras de granulometría y plasticidad en SVG y PNG. La función de modelo selecciona los puntos y diámetros de la base SUCS y amplía automáticamente los límites logarítmicos cuando hace falta.

| Función | Responsabilidad |
|---|---|
| `_modelo_curva_granulometrica()` | Seleccionar puntos, marcas, límites y estado de coeficientes |
| `_crear_figura_granulometrica()` | Dibujar curva, regiones, cuadrícula, proyecciones y etiquetas |
| `generar_curva_granulometrica()` | Exportar curva SVG/PNG |
| `generar_carta_plasticidad()` | Dibujar zonas, líneas A/U y punto LL/IP; exportar SVG/PNG |

La curva incluye el eje de pasantes y retenidos, etiquetas de tamices usados y la región de finos. En el caso de D10 estimado, se representa el segmento discontinuo y la marca correspondiente. Las etiquetas se ajustan en función de la ubicación de los puntos. La carta tiene límites gráficos fijos de LL 0–110 e IP 0–60; si el punto queda fuera, se muestra un mensaje de fuera de escala en lugar de moverlo. Para NP no se grafica un IP ficticio.

**Código fuente completo — celda Python 8** (índice del archivo, desde 0).

```python
def _modelo_curva_granulometrica(datos: dict[str, Any]) -> dict[str, Any]:
    base = datos["base_sucs"]
    puntos: list[dict[str, Any]] = base["puntos_curva"]
    if not puntos:
        raise ValueError("No hay tamaños positivos medidos para generar la curva.")
    x = [float(p["diametro"]) for p in puntos]
    if any(not math.isfinite(d) or d <= 0.0 for d in x):
        raise ValueError("La escala logarítmica exige diámetros positivos.")

    marcas: list[dict[str, Any]] = []
    for pct in (10, 30, 60):
        d = base["coeficientes"].get(f"d{pct}")
        if d is not None:
            marcas.append({"porcentaje": pct, "diametro": float(d), "estimado": bool(pct == 10 and base["coeficientes_estimados"])})

    todos_d = x + [float(m["diametro"]) for m in marcas]
    izq = 10.0 ** math.ceil(math.log10(max([100.0] + todos_d)))
    der = 10.0 ** math.floor(math.log10(min([0.01] + todos_d)))
    if max(todos_d) >= izq:
        izq *= 10.0
    if min(todos_d) <= der:
        der /= 10.0
    return dict(puntos=puntos, marcas=marcas, limites=(izq, der), normalizada=base["normalizada"], estado=base["estado_coeficientes"])


def _crear_figura_granulometrica(datos: dict[str, Any]):
    modelo = _modelo_curva_granulometrica(datos)
    puntos, marcas = modelo["puntos"], modelo["marcas"]
    x = [float(p["diametro"]) for p in puntos]
    y = [float(p["pasante"]) for p in puntos]
    izq, der = modelo["limites"]
    azul, rojo, naranja = "#182A40", "#A5232F", "#B65E08"

    fig = Figure(figsize=(12.4, 4.5))
    FigureCanvasAgg(fig)
    ax = fig.add_subplot(111)
    fig.subplots_adjust(left=0.073, right=0.925, bottom=0.20, top=0.70)
    ax.set_xscale("log")
    ax.set_xlim(izq, der)
    ax.set_ylim(0, 100)
    ax.set_axisbelow(True)

    ax.xaxis.set_major_locator(ticker.LogLocator(base=10, numticks=100))
    ax.xaxis.set_major_formatter(ticker.FuncFormatter(lambda v, _: f"{v:g}"))
    ax.xaxis.set_minor_locator(ticker.LogLocator(base=10, subs=np.arange(2, 10), numticks=100))

    def etiqueta_secundaria(v: float, _pos: Any) -> str:
        if v <= 0.0 or math.log10(izq / der) > 6.0:
            return ""
        mantisa = v / (10.0 ** math.floor(math.log10(v) + 1e-10))
        return f"{v:g}" if any(math.isclose(mantisa, k, abs_tol=1e-7) for k in (2, 5)) else ""

    ax.xaxis.set_minor_formatter(ticker.FuncFormatter(etiqueta_secundaria))
    ax.set_yticks(range(0, 101, 10))
    ax.grid(which="major", axis="both", lw=0.7, color="#9BA4AE")
    ax.grid(which="minor", axis="x", lw=0.32, color="#D0D5DB")
    ax.tick_params(axis="both", labelsize=9, length=3)
    ax.tick_params(axis="x", which="minor", length=2, labelsize=8, pad=3)
    ax.set_ylabel("PORCENTAJE QUE PASA (%)", fontweight="bold", fontsize=9.5)
    ax.set_xlabel("TAMAÑO DE PARTÍCULA (mm) — ESCALA LOGARÍTMICA", fontweight="bold", fontsize=10, labelpad=7)
    fig.suptitle(f"ANÁLISIS GRANULOMÉTRICO — {datos['muestra']['id']}", fontsize=12, fontweight="bold", y=0.965)

    regiones = [
        (izq, 75.0, "SOBRETAMAÑO", "#F0F1F3"), (75.0, 4.75, "GRAVA", "#E5EAF0"),
        (4.75, 0.075, "ARENA", "#EDF0F3"), (0.075, der, "FINOS", "#E4EAF1"),
    ]
    for a, b, nombre, color in regiones:
        a, b = min(a, izq), max(b, der)
        if a <= b:
            continue
        ax.axvspan(b, a, color=color, alpha=0.26, zorder=0, linewidth=0)
        ax.add_patch(Rectangle((b, 1.30), a - b, 0.105, transform=ax.get_xaxis_transform(), clip_on=False, facecolor=color, edgecolor="#8B96A2", lw=0.65))
        if math.log10(a / b) / math.log10(izq / der) >= 0.075:
            ax.text(math.sqrt(a * b), 1.352, nombre, transform=ax.get_xaxis_transform(), fontsize=8.5, fontweight="bold", color=azul, ha="center", va="center", clip_on=False)

    for d in (4.75, 0.075):
        ax.axvline(d, color="#526B85", lw=1.15, zorder=2)
    ax.plot(x, y, color=azul, lw=1.9, marker="o", ms=3.5, zorder=3)

    ax_top = ax.twiny()
    ax_top.set_xscale("log")
    ax_top.set_xlim(izq, der)
    fig.canvas.draw()
    candidatos: dict[float, str] = {float(p["diametro"]): str(p["tamiz"]) for p in puntos}
    candidatos.update({4.75: "N.º 4", 0.075: "N.º 200"})
    seleccion: list[float] = []
    for d in sorted(candidatos, key=lambda val: (val not in (4.75, 0.075), -val)):
        px = ax.transData.transform((d, 0))[0]
        if all(abs(px - ax.transData.transform((v, 0))[0]) >= 14 for v in seleccion):
            seleccion.append(d)
    seleccion.sort(reverse=True)
    ax_top.set_xticks(seleccion)
    ax_top.set_xticklabels([candidatos[d] for d in seleccion], fontsize=7.8, rotation=58, ha="left", rotation_mode="anchor")
    ax_top.tick_params(axis="x", length=2, pad=2)
    ax_top.xaxis.set_minor_locator(ticker.NullLocator())
    ax_top.set_xlim(izq, der)

    ax_right = ax.twinx()
    ax_right.set_ylim(100, 0)
    ax_right.set_yticks(range(0, 101, 20))
    ax_right.tick_params(axis="y", labelsize=9, length=3)
    ax_right.set_ylabel("RETENIDO ACUMULADO (%)", fontweight="bold", fontsize=9.5)
    ax_right.grid(False)

    for m in marcas:
        d, p = float(m["diametro"]), int(m["porcentaje"])
        color = naranja if m["estimado"] else rojo
        if m["estimado"]:
            ax.plot([x[-1], d], [y[-1], 10], color=naranja, lw=2.0, ls=(0, (4, 3)), zorder=4)
        ax.plot([izq, d, d], [p, p, 0], ls=":", lw=0.85, color=color, zorder=2.5)
        ax.scatter(d, p, s=31, color=color, edgecolor="white", linewidth=0.6, zorder=5)

    fig.canvas.draw()
    ocupadas = []
    puntos_px = [ax.transData.transform((d, p)) for d, p in zip(x, y)]
    opciones_pos = [
        (9, 10, "left", "bottom"), (-9, 10, "right", "bottom"), (9, -10, "left", "top"), (-9, -10, "right", "top"),
        (18, 24, "left", "bottom"), (-18, 24, "right", "bottom"), (18, -24, "left", "top"), (-18, -24, "right", "top"),
        (0, 23, "center", "bottom"), (0, -23, "center", "top"),
    ]
    for m in marcas:
        d, p = float(m["diametro"]), int(m["porcentaje"])
        color = naranja if m["estimado"] else rojo
        texto = f"D{p}{'*' if m['estimado'] else ''} = {d:.4g} mm"
        anot = ax.annotate(
            texto, (d, p), xytext=(9, 10), textcoords="offset points", fontsize=8.5, color=color, zorder=7,
            bbox=dict(facecolor="white", edgecolor="none", alpha=0.91, pad=1.4),
            arrowprops=dict(arrowstyle="-", color=color, lw=0.6, shrinkA=2, shrinkB=4),
        )
        mejor = None
        for dx, dy, ha, va in opciones_pos:
            anot.set_position((dx, dy))
            anot.set_ha(ha)
            anot.set_va(va)
            fig.canvas.draw()
            parche = anot.get_bbox_patch()
            if parche is None:
                continue
            caja = parche.get_window_extent(fig.canvas.get_renderer()).expanded(1.035, 1.07)
            interior = caja.x0 >= ax.bbox.x0 + 2 and caja.x1 <= ax.bbox.x1 - 2 and caja.y0 >= ax.bbox.y0 + 2 and caja.y1 <= ax.bbox.y1 - 2
            if not interior or any(caja.overlaps(c) for c in ocupadas):
                continue
            penalidad = sum(caja.contains(px, py) for px, py in puntos_px)
            if mejor is None or penalidad < mejor[0]:
                mejor = (penalidad, (dx, dy, ha, va), caja)
            if penalidad == 0:
                break
        if mejor is not None:
            dx, dy, ha, va = mejor[1]
            anot.set_position((dx, dy))
            anot.set_ha(ha)
            anot.set_va(va)
            ocupadas.append(mejor[2])
        else:
            anot.remove()
            m["etiqueta_en_leyenda"] = texto

    notas: list[str] = []
    if modelo["normalizada"]:
        notas.append(f"Curva en base SUCS (pasante de 75 mm; P75={datos['base_sucs']['P75']:g} %).")
    if any(m["estimado"] for m in marcas):
        notas.append("* D10 extrapolado; Cu y Cc estimados.")
    if not any(m["porcentaje"] == 10 for m in marcas):
        notas.append("D10 no determinado con los datos disponibles.")
    if modelo["estado"] == "NO_APLICA":
        notas.append("Finos > 12 %: Cu y Cc no aplican.")
    notas.extend(str(m["etiqueta_en_leyenda"]) for m in marcas if "etiqueta_en_leyenda" in m)
    if notas:
        fig.text(0.5, 0.028, "\n".join(textwrap.wrap("   |   ".join(notas), width=125)), ha="center", va="bottom", fontsize=8, color=azul)
    return fig, ax, modelo


def generar_curva_granulometrica(datos: dict[str, Any], carpeta: str | Path) -> tuple[Path, Path]:
    carpeta = Path(carpeta)
    carpeta.mkdir(parents=True, exist_ok=True)
    with plt.rc_context({"svg.fonttype": "path", "font.family": "DejaVu Sans"}):
        fig, _, _ = _crear_figura_granulometrica(datos)
        svg, png = carpeta / "curva_granulometrica.svg", carpeta / "curva_granulometrica.png"
        try:
            fig.savefig(svg, format="svg", facecolor="white")
            fig.savefig(png, dpi=240, facecolor="white")
        finally:
            plt.close(fig)
    return svg, png


def generar_carta_plasticidad(datos: dict[str, Any], carpeta: str | Path) -> tuple[Path, Path]:
    carpeta = Path(carpeta)
    carpeta.mkdir(parents=True, exist_ok=True)
    att = datos["atterberg"]
    ll, ip = att.get("ll_num"), att.get("ip_num")
    diag_sucs = datos.get("sucs", {}).get("datos_calculados", {})
    np_conf = bool(att.get("es_np", False))
    identificador = datos["muestra"]["id"]

    with plt.rc_context({"svg.fonttype": "path", "font.family": "DejaVu Sans"}):
        fig, ax = plt.subplots(figsize=(8, 4))
        fig.subplots_adjust(left=0.09, right=0.73, bottom=0.15, top=0.89)
        ax.set_title("Carta de Plasticidad", fontsize=14)
        ax.set_xlabel("Límite Líquido LL (%)", fontsize=12)
        ax.set_ylabel("Índice de Plasticidad IP (%)", fontsize=12)
        ax.set_xlim(0, 110)
        ax.set_ylim(0, 60)
        ax.set_xticks(np.arange(0, 111, 10))
        ax.set_yticks([4, 7, 10, 20, 30, 40, 50, 60])
        ax.grid(True, which="both", linestyle="--", linewidth=0.4, zorder=0)

        ax.plot([LL_U_VERTICAL, LL_U_VERTICAL, 8.0 + 60.0 / 0.9], [0, IP_U_UNION, 60], "k--", label="Línea U (control empírico)", alpha=0.65, zorder=4)
        ax.text(40, 31, "Línea U", color="k", rotation=42, zorder=5)
        ax.plot([0, LL_A4, 20.0 + 60.0 / 0.73], [4, 4, 60], "k--", label="Línea A: IP=4 / 0.73(LL-20)", alpha=0.7, zorder=4)
        ax.text(60, 31, "Línea A", color="k", rotation=36, zorder=5)
        ax.axline((0, 0), slope=1, color="k", ls="--", alpha=0.5, zorder=3)
        ax.axvline(50, color="k", ls="--", alpha=0.5, zorder=3)
        ax.hlines(7, 7, 20.0 + 7.0 / 0.73, color="k", ls="--", alpha=0.5, zorder=3)

        x_l = np.linspace(0, 50, 501)
        a_l = np.maximum(4.0, 0.73*(x_l-20.0))
        x_h = np.linspace(50, 110, 601)
        a_h = np.maximum(4.0, 0.73*(x_h-20.0))
        ax.fill_between(x_l, 0, np.minimum(a_l, x_l), color="red", alpha=0.2, label="ML / OL", zorder=1)
        ax.fill_between(x_l, a_l, np.minimum(7, x_l), where=(a_l <= np.minimum(7, x_l)).tolist(), interpolate=True, color="blue", alpha=0.2, label="CL-ML", zorder=1)
        piso_cl = np.maximum(7, a_l)
        ax.fill_between(x_l, piso_cl, x_l, where=(x_l >= piso_cl).tolist(), interpolate=True, color="green", alpha=0.2, label="CL / OL", zorder=1)
        ax.fill_between(x_h, 0, a_h, color="purple", alpha=0.2, label="MH / OH", zorder=1)
        ax.fill_between(x_h, a_h, x_h, color="gray", alpha=0.2, label="CH / OH", zorder=1)

        x_u = np.linspace(LL_U_VERTICAL, 110, 500)
        y_u = 0.9*(x_u-8.0)
        ax.axvspan(0, LL_U_VERTICAL, facecolor="none", edgecolor="#999999", hatch="///", lw=0, alpha=0.25, zorder=2)
        ax.fill_between(x_u, y_u, 60, where=(y_u <= 60).tolist(), facecolor="none", edgecolor="#999999", hatch="///", lw=0, alpha=0.25, zorder=2)

        diag = diag_sucs if "fuera_U" in diag_sucs else _evaluar_casagrande(ll, ip, np_conf, MARGEN_FRONTERA_SUCS)
        color_punto = "#b45309" if diag["fuera_U"] else "#c70026"
        alerta = " / fuera de U: revisar" if diag["fuera_U"] else ""
        if diag.get("aplica_tolerancia_A"):
            alerta += " / criterio académico A"

        if not np_conf and ll is not None and ip is not None:
            if 0.0 <= ll <= 110.0 and 0.0 <= ip <= 60.0:
                ax.scatter([ll], [ip], s=130, color="#ff4d4d", alpha=0.30, zorder=7)
                ax.scatter([ll], [ip], s=45, color=color_punto, edgecolor="white", linewidth=0.8, zorder=8,
                           label=f"Muestra {identificador}: LL={ll:.2f}, IP={ip:.2f}{alerta}")
                ax.annotate(identificador, xy=(ll, ip), xytext=(7, 7), textcoords="offset points", fontsize=9, fontweight="bold", color=color_punto, zorder=9)
            else:
                ax.text(0.98, 0.97, f"Muestra {identificador}: LL={ll:.2f}, IP={ip:.2f} (fuera de escala)",
                        transform=ax.transAxes, ha="right", va="top", fontsize=8, bbox={"facecolor": "white", "edgecolor": "#888", "alpha": 0.95}, zorder=9)
        elif np_conf:
            ll_txt = f"{ll:.2f} %" if ll is not None else "NP / no indicado"
            ax.text(0.98, 0.97, f"Muestra {identificador}: NP (LL={ll_txt}; IP no medido)",
                    transform=ax.transAxes, ha="right", va="top", fontsize=8, bbox={"facecolor": "white", "edgecolor": "#666", "alpha": 0.95}, zorder=9)
        else:
            ax.text(0.98, 0.97, f"Muestra {identificador}: faltan LL/IP para ubicar el punto",
                    transform=ax.transAxes, ha="right", va="top", fontsize=8, bbox={"facecolor": "white", "edgecolor": "#666", "alpha": 0.95}, zorder=9)

        ax.legend(loc="upper left", bbox_to_anchor=(1.01, 1), fontsize=8, framealpha=0.95)
        svg, png = carpeta / "carta_plasticidad.svg", carpeta / "carta_plasticidad.png"
        fig.savefig(svg, format="svg", bbox_inches="tight", facecolor="white")
        fig.savefig(png, dpi=240, bbox_inches="tight", facecolor="white")
        plt.close(fig)
    return svg, png
```

**Interpretación técnica.** Los SVG son adecuados para incorporar figuras nítidas en Typst, y los PNG permiten su revisión independiente. Las zonas de color de la carta constituyen una representación visual; la clasificación se determina mediante el módulo SUCS, no leyendo el color de un píxel.

## 13. Código: plantilla Typst y controlador

**Sección 5 del notebook — celda 10.** Integra diseño del reporte, configuración institucional, registro, cálculo consolidado y emisión. `TYPST_PLANTILLA` es una cadena Python que contiene el documento Typst completo; se conserva dentro del bloque Python como en el notebook original.

| Función / elemento | Responsabilidad |
|---|---|
| `TYPST_PLANTILLA` | Encabezado, tablas, pie, figuras y segunda hoja condicional |
| `_leer_configuracion_reporte()` | Validar campos obligatorios del JSON institucional |
| `_proponer_emision()` | Recuperar o proponer el identificador de informe |
| `_confirmar_emision()` | Registrar un correlativo nuevo tras una compilación válida |
| `_compilar_typst()` | Generar PDF mediante biblioteca o CLI |
| `_contar_paginas_pdf()` | Verificar cantidad de páginas con pypdf |
| `consolidar_resultados()` | Integrar granulometría, plasticidad, SUCS, AASHTO y campos de salida |
| `ejecutar_geocode()` | Coordinar todo el proceso y devolver datos y ruta PDF |

La plantilla inserta los valores de `datos.json` y comprueba el intervalo de finos SUCS para elegir figuras. Las advertencias se ubican en una fila que abarca la tabla de clasificación. La firma y el pie institucional se mantienen en el pie de página. El PDF temporal se sustituye por el definitivo únicamente cuando cumple la paginación esperada.

**Código fuente completo — celda Python 10** (índice del archivo, desde 0).

```python
TYPST_PLANTILLA = r"""
#let datos = json("datos.json")

#set page(
  paper: "a4",
  margin: (top: 1.1cm, bottom: 4.5cm, left: 1.3cm, right: 1.3cm),
  footer: [
    #grid(
      columns: (1fr, 6.5cm),
      gutter: 8pt,
      [],
      align(center)[
        #line(length: 100%, stroke: 0.6pt + black)
        #v(1pt)
        #text(size: 7pt, weight: "bold")[Responsable técnico: #datos.muestra.responsable] \
        #text(size: 6.8pt)[#datos.reporte.institucion.grupo - FIC UNI]
      ]
    )
    #v(6pt)
    #set text(size: 7.5pt, fill: rgb("#1B365D"))
    #line(length: 100%, stroke: 0.6pt + rgb("#1B365D"))
    #v(-2pt)
    #datos.reporte.pie.direccion \
    Teléfonos: #datos.reporte.pie.telefonos \
    Correo-e: #datos.reporte.pie.correo / LinkedIn: #datos.reporte.pie.linkedin
  ]
)

#set text(font: "Arial", size: 8.5pt, fill: black)

#let gris_titulo = rgb("#C8C8C8")
#let gris_subtitulo = rgb("#E2E2E2")
#let gris_celda = rgb("#F5F5F5")

#let encabezado_institucional(alto_logo: 2.1cm) = {
  grid(
    columns: (1.8cm, 1fr, 2.2cm),
    gutter: 8pt,
    align: (center + horizon, left + horizon, right + horizon),
    box(height: alto_logo)[#image("logo_institucion.png", height: 100%, fit: "contain")],
    [
      #text(size: 11pt, weight: "bold")[#datos.reporte.institucion.universidad] \
      #text(size: 9.5pt, weight: "bold")[#datos.reporte.institucion.facultad] \
      #text(size: 9.5pt, weight: "bold")[#datos.reporte.institucion.grupo] \
      #text(size: 9.5pt, weight: "bold")[#datos.reporte.institucion.laboratorio]
    ],
    box(height: alto_logo)[#image("logo_geogroup.png", height: 100%, fit: "contain")]
  )
  align(center)[
    #text(size: 11pt, weight: "bold")[#underline[#datos.reporte.titulo]] \
    #text(size: 8.5pt)[(#datos.reporte.normas)]
  ]
}

// =========================================================================
// HOJA 1: REPORTE PRINCIPAL (VERTICAL A4)
// =========================================================================
#encabezado_institucional()
#v(4pt)

#grid(
  columns: (2.7cm, 0.3cm, 1fr, 4.2cm),
  row-gutter: 3.5pt,
  [*Informe*], [:], [*#datos.emision.codigo*],
  align(right)[#text(size: 7.5pt)[Fecha: *#datos.emision.fecha_texto*]],
  [*Solicitante*], [:], [#datos.muestra.solicitante],
  align(right)[#text(size: 7.5pt)[Hora: *#datos.emision.hora*]],
  [*Proyecto*], [:], [#datos.muestra.proyecto], [],
  [*Ubicación*], [:], [#datos.muestra.ubicacion], [],
)

#line(length: 100%, stroke: 1.2pt + black)
#v(2pt)

#grid(
  columns: (2.7cm, 0.3cm, 1fr, 4.2cm),
  row-gutter: 3.5pt,
  [*Calicata N°*], [:], [#datos.muestra.calicata],
  context align(right)[Hoja : #counter(page).display() de #counter(page).final().first()],
  [*Muestra*], [:], [*#datos.muestra.id*], [],
  [*Profundidad (m)*], [:], [#datos.muestra.profundidad_texto], [],
)

#v(6pt)

#let filas_tamices = datos.tabla_granulometrica.filter(r => r.abertura_num > 0)
#let filas_tabla = datos.tabla_granulometrica
#let tiene_granulometria = filas_tamices.len() > 0 and datos.granulometria.valida
#let p200_sucs = datos.base_sucs.P200
#let es_suelo_grueso_sucs = p200_sucs != none and p200_sucs < 50
#let es_granular_limpio = p200_sucs == none or p200_sucs < 5
#let es_grueso_doble_grafica = es_suelo_grueso_sucs and p200_sucs >= 5 and p200_sucs <= 12

#grid(
  columns: (42%, 56%),
  gutter: 2%,

  table(
    columns: (1fr, 1.3fr, 1.4fr),
    align: (center, center, center),
    stroke: 0.5pt + black,
    inset: 2.6pt,
    table.cell(colspan: 3, fill: gris_titulo, align: center)[*Granulometría por tamizado - D6913*],
    table.cell(fill: gris_subtitulo, align: center + horizon)[*Tamiz*],
    table.cell(fill: gris_subtitulo)[*Abertura \ (mm)*],
    table.cell(fill: gris_subtitulo)[*Acum. que Pasa \ (%)*],
    ..if tiene_granulometria {
      filas_tabla.map(r => ([#r.tamiz], [#r.abertura], [#r.pct_pasa])).flatten()
    } else {
      (table.cell(colspan: 3, inset: 12pt)[_Ensayo granulométrico no requerido_],)
    }
  ),

  [
    #table(
      columns: (2.3cm, 1fr, 0.9cm, 1.3cm),
      align: (center, left, center, center),
      stroke: 0.5pt + black,
      inset: 2.7pt,
      table.cell(colspan: 4, fill: gris_titulo)[*Contenido de humedad - D2216*],

      table.cell(rowspan: 3, align: center + horizon, fill: gris_celda)[*Límites de \ consistencia \ D4318*],
      [Límite Líquido], [(%)], [#datos.atterberg.ll],
      [Límite Plástico], [(%)], [#datos.atterberg.lp],
      [Índice de Plasticidad], [(%)], [#datos.atterberg.ip],

      table.cell(rowspan: 5, align: center + horizon, fill: gris_celda)[*Resultados de \ granulometría \ (base SUCS)*],
      [Coeficiente de Uniformidad (Cu)], [---], [#datos.base_sucs.cu_reporte],
      [Coeficiente de Curvatura (Cc)], [---], [#datos.base_sucs.cc_reporte],
      [Grava [ N° 4 < Ø < 3" ]], [(%)], [#datos.base_sucs.fracciones_reporte.grava],
      [Arena [ N° 200 < Ø < N° 4 ]], [(%)], [#datos.base_sucs.fracciones_reporte.arena],
      [Finos [ Ø < N° 200 ]], [(%)], [#datos.base_sucs.fracciones_reporte.finos],

      ..if es_suelo_grueso_sucs and datos.base_sucs.nota_coeficientes != "" {
        (table.cell(colspan: 4, align: left, inset: 2.5pt)[
          #text(size: 7pt)[#datos.base_sucs.nota_coeficientes]
        ],)
      } else { () },
    )

    #v(4pt)

    #table(
      columns: (2.2cm, 1.7cm, 1fr),
      align: (center + horizon, center + horizon, left + horizon),
      stroke: 0.5pt + black,
      inset: 3.6pt,
      table.cell(colspan: 3, fill: gris_titulo, align: center)[*Clasificación - D3282 / D2487*],
      table.cell(fill: gris_subtitulo)[*AASHTO*],
      table.cell(colspan: 2, fill: gris_subtitulo, align: center)[*SUCS*],
      [#text(size: 11pt, weight: "bold")[#datos.aashto.clasificacion_completa]],
      [#if datos.sucs.simbolo == "No determinado" [
        #text(size: 8pt, weight: "bold")[No \ determinado]
      ] else [#text(size: 9.5pt, weight: "bold")[#datos.sucs.simbolo]]],
      [#text(size: 8pt, weight: "bold")[#datos.sucs.nombre]],
      ..if datos.sucs.estado != "OK" or datos.sucs.alternativas.len() > 0 or datos.sucs.advertencias.len() > 0 {
        (table.cell(colspan: 3, align: left + top, inset: 3pt)[
          #set text(size: 7pt)
          #set par(leading: 0.3em)
          #if datos.sucs.estado != "OK" [
            #strong[Estado SUCS: #datos.sucs.estado]
            #if datos.sucs.estado == "REVISION" and datos.sucs.simbolo != "No determinado" [ (símbolo provisional)]
          ]
          #if datos.sucs.alternativas.len() > 0 [#linebreak() #strong[Sensibilidad:] #datos.sucs.alternativas.join(", ")]
          #for aviso in datos.sucs.advertencias [#linebreak() #aviso]
        ],)
      } else { () },
    )
  ]
)

#v(3pt)

#let alto_grafico = 8.1cm
#table(
  columns: (1fr,),
  stroke: 0.6pt + black,
  inset: 0pt,
  ..if es_granular_limpio {
    (
      table.cell(fill: gris_titulo, inset: 3.5pt, align: center)[*CURVA GRANULOMÉTRICA*],
      align(center)[
        #box(height: alto_grafico, width: 100%, inset: 3pt)[
          #image("curva_granulometrica.svg", width: 100%, height: 100%, fit: "contain")
        ]
      ],
    )
  } else {
    (
      table.cell(fill: gris_titulo, inset: 3.5pt, align: center)[*CARTA DE PLASTICIDAD DE CASAGRANDE*],
      align(center)[
        #box(height: alto_grafico, width: 100%, inset: 3pt)[
          #image("carta_plasticidad.svg", width: 100%, height: 100%, fit: "contain")
        ]
      ],
    )
  }
)

// =========================================================================
// HOJA 2 (HORIZONTAL A4): SOLO PARA GRUESOS CON FINOS ENTRE 5% Y 12%
// =========================================================================
#if es_grueso_doble_grafica {
  page(flipped: true)[
    #encabezado_institucional(alto_logo: 1.5cm)
    #v(3pt)
    #line(length: 100%, stroke: 1.0pt + black)
    #v(2pt)
    #grid(
      columns: (auto, 1fr, auto, 1fr, auto, auto),
      gutter: 8pt,
      [*Informe:* #datos.emision.codigo],
      [*Proyecto:* #datos.muestra.proyecto],
      [*Calicata:* #datos.muestra.calicata],
      [*Muestra:* #datos.muestra.id (Prof.: #datos.muestra.profundidad_texto m)],
      [*SUCS:* #datos.sucs.simbolo],
      context [Hoja : #counter(page).display() de #counter(page).final().first()],
    )
    #v(4pt)
    #table(
      columns: (1fr,),
      stroke: 0.6pt + black,
      inset: 0pt,
      table.cell(fill: gris_titulo, inset: 3.5pt, align: center)[*CURVA GRANULOMÉTRICA (BASE SUCS)*],
      align(center)[
        #box(height: 10.2cm, width: 100%, inset: 4pt)[
          #image("curva_granulometrica.svg", width: 100%, height: 100%, fit: "contain")
        ]
      ],
    )
  ]
}
"""


def _leer_configuracion_reporte() -> dict[str, Any]:
    if not RUTA_CONFIG_REPORTE.is_file():
        raise FileNotFoundError(f"Falta configuracion_reporte.json: {RUTA_CONFIG_REPORTE}")
    config = json.loads(RUTA_CONFIG_REPORTE.read_text(encoding="utf-8"))
    rutas_req = [
        ("titulo",), ("normas",), ("institucion", "universidad"), ("institucion", "facultad"),
        ("institucion", "grupo"), ("institucion", "laboratorio"), ("pie", "direccion"),
        ("pie", "telefonos"), ("pie", "correo"), ("pie", "linkedin"),
    ]
    for ruta in rutas_req:
        val = config
        for llave in ruta:
            if not isinstance(val, dict) or llave not in val:
                raise ValueError(f"Falta {'.'.join(ruta)} en configuracion_reporte.json.")
            val = val[llave]
        if not isinstance(val, str) or not val.strip():
            raise ValueError(f"{'.'.join(ruta)} no puede estar vacío.")
    opcionales = config.setdefault("metadatos_opcionales", {})
    config["metadatos_opcionales"] = {
        k: _texto_o_no_indicado(opcionales.get(k)) for k in ("observacion", "contenido_humedad", "limite_contraccion")
    }
    return config


def _proponer_emision(meta: dict[str, Any]) -> tuple[dict[str, Any], dict[str, Any], str, bool]:
    ahora = _fecha_peru()
    anio = str(ahora.year)
    registro: dict[str, Any] = (
        json.loads(RUTA_REGISTRO.read_text(encoding="utf-8"))
        if RUTA_REGISTRO.is_file() else {"ultimo_por_anio": {}, "informes": {}}
    )
    clave = json.dumps([meta["proyecto"], meta["calicata"], meta["id"]], ensure_ascii=False, separators=(",", ":"))
    if clave in registro.get("informes", {}):
        return registro["informes"][clave], registro, clave, False
    sig = int(registro.get("ultimo_por_anio", {}).get(anio, 0)) + 1
    emision: dict[str, Any] = {
        "codigo": f"GG{anio[-2:]}-{sig:04d}",
        "fecha": ahora.strftime("%d/%m/%Y"),
        "fecha_texto": f"{ahora.day} de {MESES_ES[ahora.month - 1]} de {ahora.year}",
        "anio": anio,
        "correlativo": sig,
    }
    return emision, registro, clave, True


def _confirmar_emision(emision: dict[str, Any], registro: dict[str, Any], clave: str, nuevo: bool) -> None:
    if not nuevo:
        return
    DIR_SALIDA.mkdir(parents=True, exist_ok=True)
    registro.setdefault("informes", {})[clave] = emision
    registro.setdefault("ultimo_por_anio", {})[emision["anio"]] = emision["correlativo"]
    tmp = RUTA_REGISTRO.with_suffix(".tmp")
    tmp.write_text(json.dumps(registro, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(RUTA_REGISTRO)


def _compilar_typst(ruta_typ: Path, ruta_pdf: Path) -> None:
    try:
        import typst  # type: ignore
        typst.compile(str(ruta_typ), output=str(ruta_pdf))
    except ImportError:
        exe = shutil.which("typst")
        if exe is None:
            raise RuntimeError(f"Typst no instalado. Ejecuta '%pip install typst'. Archivo .typ: {ruta_typ}")
        proc = subprocess.run([exe, "compile", str(ruta_typ), str(ruta_pdf)], capture_output=True, text=True)
        if proc.returncode != 0:
            raise RuntimeError("Error Typst: " + proc.stderr[-2500:])
    if not ruta_pdf.exists() or ruta_pdf.read_bytes()[:5] != b"%PDF-":
        raise RuntimeError(f"No se generó un PDF válido: {ruta_pdf}")


def _contar_paginas_pdf(ruta_pdf: Path) -> int:
    from pypdf import PdfReader
    return len(PdfReader(str(ruta_pdf)).pages)


def consolidar_resultados(lectura: dict[str, Any], granulometria: dict[str, Any]) -> dict[str, Any]:
    att = lectura["atterberg"]
    params = granulometria["pasantes"]
    base_sucs = granulometria["base_sucs"]
    coef_sucs = base_sucs["coeficientes"]

    entrada_ll = att["ll_num"] if att["ll_num"] is not None else ("NP" if att["estado_ll"] == "NP" else None)
    entrada_lp = att["lp_num"] if att["lp_num"] is not None else ("NP" if att["estado_lp"] == "NP" else None)

    sucs = clasificar_sucs(
        P4=base_sucs["P4"], P200=base_sucs["P200"], LL=entrada_ll, LP=entrada_lp, IP=att["ip_num"],
        Cu=coef_sucs["cu"], Cc=coef_sucs["cc"], no_plastico=att["es_np"],
        relacion_LL_secado=RELACION_LL_SECADO, es_turba=ES_TURBA, margen_frontera=MARGEN_FRONTERA_SUCS,
    )
    aashto = clasificar_aashto(
        P10=params["P10"], P40=params["P40"], P200=params["P200"],
        LL=entrada_ll, LP=entrada_lp, IP=att["ip_num"], NP=att["es_np"], es_a8=ES_A8,
    )

    if base_sucs["coeficientes_estimados"] and not ES_TURBA and sucs["simbolo"] is not None:
        sucs["estado"] = "REVISION"
    if base_sucs["aviso"] and not ES_TURBA:
        sucs["advertencias"].append(base_sucs["aviso"])
        if (not base_sucs["verificada"] or base_sucs.get("frontera_redondeo", False)) and sucs["estado"] == "OK":
            sucs["estado"] = "REVISION"

    sucs["simbolo"] = sucs.get("simbolo") or "No determinado"
    sucs["nombre"] = sucs.get("nombre") or "Clasificación no determinada"
    aashto["clasificacion_completa"] = aashto.get("clasificacion") or "No determinado"
    aashto["ig"] = aashto.get("IG")

    def fmt_coef(clave: str) -> str:
        if base_sucs["estado_coeficientes"] == "NO_APLICA":
            return "N/A"
        val = coef_sucs[clave]
        return "—" if val is None else f"{redondear_2(val):.2f}{'*' if base_sucs['coeficientes_estimados'] else ''}"

    return {
        **granulometria,
        "base_sucs": {**base_sucs, "cu_reporte": fmt_coef("cu"), "cc_reporte": fmt_coef("cc"),
                       "fracciones_reporte": {k: f"{v:.2f}" if isinstance(v,(int,float)) else v for k,v in base_sucs["fracciones"].items()}},
        "precision": {"decimales": 2, "redondeo": "ROUND_HALF_UP", "tolerancia_linea_A": float(_tolerancia_a()), "criterio": "académico"},
        "muestra": lectura["muestra"],
        "atterberg": att,
        "sucs": sucs,
        "aashto": aashto,
    }


def ejecutar_geocode(ruta_excel: str | Path | None = None, generar_pdf: bool = True) -> tuple[dict[str, Any], Optional[Path]]:
    ruta_excel = Path(ruta_excel) if ruta_excel else DIR_ENTRADA / "GEOCODE_Plantilla.xlsx"
    lectura = leer_plantilla_excel(ruta_excel)
    granulo = calcular_granulometria(lectura)
    datos = consolidar_resultados(lectura, granulo)

    emision, registro, clave, nuevo = _proponer_emision(datos["muestra"])
    emision = dict(emision)
    instante = _fecha_peru()
    emision["hora"] = instante.strftime("%H:%M:%S")
    emision["fecha_generacion"] = instante.strftime("%d/%m/%Y")
    datos["emision"] = emision
    datos["reporte"] = _leer_configuracion_reporte()

    carpeta = DIR_SALIDA / "reportes" / f"{emision['codigo']}_{_slug(datos['muestra']['id'])}"
    carpeta.mkdir(parents=True, exist_ok=True)
    for logo in ("logo_institucion.png", "logo_geogroup.png"):
        origen = DIR_RECURSOS / logo
        if not origen.exists():
            raise FileNotFoundError(f"Falta el recurso gráfico: {origen}")
        shutil.copy2(origen, carpeta / logo)

    generar_curva_granulometrica(datos, carpeta)
    generar_carta_plasticidad(datos, carpeta)

    (carpeta / "datos.json").write_text(json.dumps(datos, indent=2, ensure_ascii=False, allow_nan=False), encoding="utf-8")
    ruta_typ = carpeta / "reporte.typ"
    ruta_pdf = carpeta / f"Informe_{emision['codigo']}_{_slug(datos['muestra']['id'])}.pdf"

    p200_sucs = datos["base_sucs"]["P200"]
    paginas_esperadas = 2 if (p200_sucs is not None and 5.0 <= float(p200_sucs) <= 12.0) else 1

    if generar_pdf:
        pdf_tmp = ruta_pdf.with_name(ruta_pdf.stem + "__tmp.pdf")
        for altura in (8.1, 7.6, 7.1, 6.6, 6.0, 5.5, 5.0, 4.5, 4.0):
            ruta_typ.write_text(TYPST_PLANTILLA.replace("alto_grafico = 8.1cm", f"alto_grafico = {altura:.1f}cm"), encoding="utf-8")
            pdf_tmp.unlink(missing_ok=True)
            _compilar_typst(ruta_typ, pdf_tmp)
            if _contar_paginas_pdf(pdf_tmp) == paginas_esperadas:
                break
        else:
            pdf_tmp.unlink(missing_ok=True)
            raise RuntimeError(f"El reporte no se ajustó a {paginas_esperadas} página(s).")
        pdf_tmp.replace(ruta_pdf)
        _confirmar_emision(emision, registro, clave, nuevo)
    else:
        ruta_typ.write_text(TYPST_PLANTILLA, encoding="utf-8")

    modo_grafica = (
        "CURVA GRANULOMÉTRICA (1 hoja)" if (p200_sucs is None or float(p200_sucs) < 5.0)
        else "CARTA DE PLASTICIDAD (Hoja 1) + CURVA GRANULOMÉTRICA HORIZONTAL (Hoja 2)" if float(p200_sucs) <= 12.0
        else "CARTA DE PLASTICIDAD (1 hoja)"
    )
    print(f"Muestra: {datos['muestra']['id']} | Proyecto: {datos['muestra']['proyecto']}")
    print(f"SUCS: {datos['sucs']['simbolo']} ({datos['sucs']['estado']}) | AASHTO: {datos['aashto']['clasificacion_completa']}")
    print(f"Gráfica PDF (P200 SUCS={p200_sucs} %): {modo_grafica}")
    if generar_pdf:
        print(f"Informe PDF: {ruta_pdf}")
    return datos, ruta_pdf if generar_pdf else None
```

**Interpretación técnica.** El controlador es el punto de entrada de la aplicación. El proceso de emisión verifica formato y paginación, no aprobación geotécnica. Las modificaciones permanentes del informe se realizan en `TYPST_PLANTILLA` y el JSON institucional; el archivo `reporte.typ` generado se sobrescribe en cada ejecución.

## 14. Código: pruebas de validación

**Sección 6 del notebook — celda 12.** Las pruebas automáticas se ejecutan antes de procesar el Excel. Utilizan casos sintéticos y regresiones de precisión, incluyendo M-06. Comprueban los símbolos simples y duales, NP, intervalos de finos, fronteras A/U, límites W/P y resultados AASHTO. Los casos de notas condicionadas verifican la selección de mensajes según el contenido de finos.

Los `assert` detienen la ejecución ante una discrepancia. Si se cambia una regla de clasificación, debe revisarse el fundamento de la prueba y actualizarse su resultado esperado solo cuando exista una justificación técnica documentada.

**Código fuente completo — celda Python 12** (índice del archivo, desde 0).

```python
casos_sucs = [
    (dict(P4=25, P200=2, Cu=5, Cc=2), "GW"),
    (dict(P4=25, P200=2, Cu=3, Cc=2), "GP"),
    (dict(P4=85, P200=2, Cu=7, Cc=2), "SW"),
    (dict(P4=85, P200=2, Cu=5, Cc=2), "SP"),
    (dict(P4=35, P200=20, LL=25, IP=6), "GC-GM"),
    (dict(P4=85, P200=20, LL=25, IP=6), "SC-SM"),
    (dict(P4=30, P200=8, Cu=5, Cc=2, LL=25, IP=6), "GW-GC"),
    (dict(P4=85, P200=8, Cu=5, Cc=2, LL=25, IP=6), "SP-SC"),
    (dict(P4=80, P200=60, LL=25, IP=6), "CL-ML"),
    (dict(P4=80, P200=60, LL=35, LP="NP"), "ML"),
    (dict(P4=80, P200=60, LL=65, LP="NP"), "MH"),
    (dict(es_turba=True), "Pt"),
]
for entradas, esperado in casos_sucs:
    assert clasificar_sucs(**entradas)["simbolo"] == esperado, (entradas, esperado)

assert clasificar_aashto(P10=90, P40=80, P200=8, IP="NP")["clasificacion"] == "A-3(0)"
assert clasificar_aashto(P10=60, P40=55, P200=30, LL=40, IP=30)["clasificacion"] == "A-2-6(3)"
assert clasificar_aashto(P200=45, LL=50, IP=10)["clasificacion"] == "A-5(3)"

filas_test = [
    dict(abertura_num=d, porcentaje_pasa=v, estado_pasante="UTILIZADO")
    for d, v in ((75.0, 100.0), (4.75, 40.0), (2.0, 30.0), (0.425, 15.0), (0.075, 3.0))
]
coef_dummy: dict[str, Optional[float]] = dict(d10=0.2, d30=2.0, d60=10.0, cu=50.0, cc=2.0)
assert preparar_base_sucs(filas_test, 40.0, 3.0, coef_dummy)["nota_coeficientes"] == ""
assert "Cu y Cc aplican y aplica la carta de plasticidad" in preparar_base_sucs(filas_test, 40.0, 8.0, coef_dummy)["nota_coeficientes"]
assert preparar_base_sucs(filas_test, 40.0, 20.0, coef_dummy)["nota_coeficientes"] == "Finos > 12 %: Cu y Cc no aplican."
assert preparar_base_sucs(filas_test, 80.0, 60.0, coef_dummy)["nota_coeficientes"] == ""
print("Pruebas unitarias de SUCS, AASHTO y notas condicionadas superadas.")

# Regresión v1.5: comparaciones exactas y criterio académico configurable.
assert redondear_2("4.565") == Decimal("4.57")
assert _preparar_plasticidad(46.92,27.31,None,False) == (46.92,27.31,19.61,False)
assert _preparar_plasticidad(25.005,20.004,None,False) == (25.01,20.0,5.01,False)
assert _preparar_plasticidad(35,"NP",None,False) == (35.0,None,None,True)
for ip, esperado in [(19.59,"SM"),(19.60,"SC"),(19.61,"SC"),(19.65,"SC"),(19.66,"SC")]:
    r = clasificar_sucs(P4=92,P200=38,LL=46.92,IP=ip,tolerancia_linea_a=0.05)
    assert r["simbolo"] == esperado, r
    if 19.60 <= ip < 19.65:
        assert r["estado"] == "REVISION" and r["simbolo_estricto"] == "SM", r
assert clasificar_sucs(P4=92,P200=38,LL=46.92,LP=27.31,tolerancia_linea_a=0)["simbolo"] == "SM"
for ll,ip,g in [(25,3.99,"ML"),(25,4,"CL-ML"),(25,7,"CL-ML"),(25,7.01,"CL"),(40,14.60,"CL"),(50,21.90,"CH"),(50,21.84,"MH"),(49.99,30,"CL")]:
    assert _grupo_finos(ll,ip,False,0.05)==g,(ll,ip,g)
assert _evaluar_casagrande(40,28.8,False)["fuera_U"] is False
assert _evaluar_casagrande(40,28.81,False)["fuera_U"] is True
assert _evaluar_casagrande(15.99,5,False)["fuera_U"] is True
for p4,cu,base in [(30,5,"GW"),(30,3,"GP"),(85,7,"SW"),(85,5,"SP")]:
    for f in [5,8,12]:
        r=clasificar_sucs(P4=p4,P200=f,Cu=cu,Cc=2,LL=46.92,IP=19.61,tolerancia_linea_a=0.05)
        assert r["simbolo"]==base+"-"+base[0]+"C",r
for f,sim in [(4.99,"GW"),(5,"GW-GC"),(12,"GW-GC"),(12.01,"GC"),(49.99,"GC"),(50,"CL")]:
    assert clasificar_sucs(P4=50,P200=f,Cu=5,Cc=2,LL=40,IP=20)["simbolo"]==sim
r=clasificar_sucs(P4=25,P200=2,Cu=3.998,Cc=2)
assert r["simbolo"]=="GW" and r["estado"]=="REVISION"
assert clasificar_sucs(P4=25,P200=2,Cu=3.994,Cc=2)["simbolo"]=="GP"
assert clasificar_sucs(P4=85,P200=2,Cu=6,Cc=3.004)["simbolo"]=="SW"
assert clasificar_sucs(P4=85,P200=2,Cu=6,Cc=3.006)["simbolo"]=="SP"
assert clasificar_aashto(P10=77,P40=54,P200=38,LL=46.92,LP=27.31)["clasificacion"]=="A-7-6(3)"
print("Pruebas de precisión v1.5 superadas.")
```

**Interpretación técnica.** La aprobación de estas pruebas verifica el comportamiento esperado en los casos incluidos, no una cobertura exhaustiva de todas las combinaciones ni una validación independiente de ASTM. Las pruebas de regresión de la tolerancia académica usan explícitamente el valor 0,05 para comparar con el modo estricto.

## 15. Código: ejecución principal

**Celda 14 del notebook.** Invoca al controlador central con el parámetro `GENERAR_PDF` de la configuración y presenta los datos principales en un `DataFrame`.

**Código fuente completo — celda Python 14** (índice del archivo, desde 0).

```python
datos_finales, ruta_informe = ejecutar_geocode(generar_pdf=GENERAR_PDF)

resumen = pd.DataFrame([{
    "Muestra": datos_finales["muestra"]["id"],
    "Proyecto": datos_finales["muestra"]["proyecto"],
    "Solicitante": datos_finales["muestra"]["solicitante"],
    "Ubicación": datos_finales["muestra"]["ubicacion"],
    "Responsable": datos_finales["muestra"]["responsable"],
    "Calicata": datos_finales["muestra"]["calicata"],
    "Profundidad (m)": datos_finales["muestra"]["profundidad_texto"],
    "P200 (%)": datos_finales["pasantes"]["P200"],
    "P200 base SUCS (%)": datos_finales["base_sucs"]["P200"],
    "Cu (base SUCS)": datos_finales["base_sucs"]["coeficientes"]["cu"],
    "Cc (base SUCS)": datos_finales["base_sucs"]["coeficientes"]["cc"],
    "SUCS": datos_finales["sucs"]["simbolo"],
    "Estado SUCS": datos_finales["sucs"]["estado"],
    "AASHTO": datos_finales["aashto"]["clasificacion_completa"],
}])
display(resumen)
```

**Interpretación técnica.** Esta celda es la que procesa la muestra real. Su resumen utiliza valores numéricos internos (por ejemplo, Cu/Cc sin el formato textual del PDF), mientras que `datos.json` permite consultar los parámetros exactos y sus campos de presentación.

---

## 16. Mantenimiento y solución de problemas

### 16.1 Mapa de mantenimiento

| Cambio requerido | Lugar de modificación |
|---|---|
| Rutas, parámetros de emisión o tolerancia de A | Sección 1, celda 2 |
| Precisión decimal | `redondear_2()`, `_r2()` y funciones de preparación (sección 1); revisar usos y formatos relacionados |
| Celdas del Excel o validación de masas | `leer_plantilla_excel()` (sección 2) |
| Interpolación, extrapolación o normalización | `interpolar_diametro()`, `estimar_d10_sucs()`, `preparar_base_sucs()` (sección 2) |
| Criterios SUCS | `clasificar_sucs()`, `_grupo_finos()`, `_evaluar_casagrande()` (sección 3) |
| AASHTO e IG | `clasificar_aashto()`, `calcular_indice_grupo()` (sección 3) |
| Gráficas y etiquetas | Sección 4 |
| Datos institucionales | `configuracion_reporte.json` y PNG de `recursos/` |
| Diseño del PDF, hoja horizontal o firma | `TYPST_PLANTILLA` (sección 5) |
| Correlativos, archivos y compilación | `ejecutar_geocode()` y funciones de registro (sección 5) |
| Pruebas y ejecución | Sección 6 |

Si necesitas integrar granulometría por hidrómetro, procesamiento por lotes, una política normativa diferente o un registro multiusuario, se requiere ampliar y validar el software. No basta con añadir filas por debajo del N.º 200: el lector contrasta el pasante de esa malla con la masa del fondo y presupone el flujo de tamizado descrito.

### 16.2 Diagnóstico de incidencias

| Mensaje o síntoma | Causa probable | Acción recomendada |
|---|---|---|
| `No se encontró entrada/GEOCODE_Plantilla.xlsx` | Ruta raíz incorrecta | Abre la carpeta raíz y comprueba el nombre y la subcarpeta |
| `ModuleNotFoundError` | Dependencia no instalada en el kernel | Ejecuta `%pip install -r requirements.txt`, reinicia y verifica intérprete |
| `Pasantes vacíos` | Fórmulas sin resultado guardado o dato ausente | Completa datos, recalcula y guarda Excel |
| `tiene pasante ... sin masa válida` | F contiene un número pero C no | Revisa las masas de la fila y sus fórmulas |
| `Total ... != tamices + fondo` | Masa total desactualizada | Comprueba C37 y la suma de masas |
| `no coincide con masas` / `no coincide con ... FONDO` | Fórmulas erróneas o resultados incoherentes | Verifica el balance y acumulados; no fuerces valores |
| `Granulometría no monótona` | Pasantes fuera del orden físico | Corrige entradas y aberturas |
| `Tamiz obligatorio ... sin porcentaje` | N.º 4, 10, 40 o 200 no disponible | Recupera el ensayo; no sustituyas por cero |
| `LL ... y LP ... incompatibles` | Combinación de NP, vacío y número no admitida | Registra la condición real del ensayo |
| `Faltan Cu/Cc` | No se pueden determinar diámetros necesarios | Revisa datos granulométricos y ensayos complementarios |
| SUCS provisional por A/U | Caso fronterizo o control empírico | Revisa diagnóstico y símbolo estricto en JSON; valida el ensayo |
| `Falta el recurso gráfico` | Logo ausente | Coloca ambos PNG requeridos en `recursos/` |
| `Falta configuracion_reporte.json` | Archivo ausente o con nombre distinto | Restituye el archivo y valida sus campos |
| `Typst no instalado` / error de compilación | Biblioteca, CLI, fuente o plantilla | Instala dependencias y revisa el mensaje de Typst |
| `El reporte no se ajustó a ... página(s)` | Diseño desbordado | Reduce textos excesivos o revisa plantilla y gráficos |
| Informe no cambia | Excel sin guardar, salida antigua o kernel desactualizado | Guarda, reinicia, ejecuta Run All y comprueba el archivo correcto |

### 16.3 Buenas prácticas para actualizar la aplicación

Respalda el notebook, las entradas, la configuración y el registro. Modifica una parte por vez; ejecuta las pruebas y compara casos de referencia. Mantén la documentación sincronizada con la versión distribuida. No cambies los parámetros de tolerancia para coincidir con un resultado esperado sin documentar la razón. Antes de una publicación externa, comprueba el PDF con los logotipos reales y en el entorno que utilizarán los destinatarios.

## 17. Alcance de la validación y referencias

### 17.1 Comprobaciones de esta edición del manual

Se inspeccionaron las siete celdas Python del notebook final, la plantilla Excel, el JSON institucional, el archivo de dependencias y el informe PDF M-10. Se ejecutaron las pruebas internas del código, se leyó la plantilla M-03 y se reprodujeron sus cálculos y las dos exportaciones gráficas SVG/PNG. No se compiló un nuevo informe PDF completo durante la preparación de este manual: no se dispuso de Typst ni de los archivos PNG institucionales como recursos independientes en los archivos recibidos. El informe M-10 sirve como referencia visual de la salida, no como comprobación de una nueva compilación.

### 17.2 Limitaciones relevantes para el uso externo

- La aplicación trabaja con una muestra por ejecución, mediante la estructura de Excel descrita; no es un sistema de gestión de laboratorios multiusuario.
- Los criterios de dos decimales, tolerancia A y extrapolación D10 son convenciones internas del proyecto y no se deben presentar como requisitos de ASTM. El IG también incorpora decisiones programadas que deben contrastarse con la norma aplicable.
- No calcula contenido de humedad, no incorpora un módulo completo de sedimentación/hidrómetro, no confirma organicidad automáticamente y no determina propiedades de resistencia, compresibilidad o permeabilidad.
- Los resultados provisionales, incompletos y los datos de ensayo atípicos requieren revisión humana antes de emitir un informe definitivo. Una compilación correcta no equivale a una aprobación técnica.
- Las dependencias no están fijadas a versiones reproducibles; verifica compatibilidad y conserva un entorno probado para la distribución.

### 17.3 Referencias y procedencia

- ASTM D2487, sistema unificado de clasificación de suelos (SUCS).
- AASHTO M 145 y ASTM D3282, clasificación de suelos y mezclas suelo-agregado para fines viales.
- ASTM D6913, análisis granulométrico por tamizado; ASTM D4318, límites de Atterberg; ASTM D2216, contenido de humedad (referencias declaradas en el informe).
- Tabla SUCS de la profesora Ing. Luisa Shuan L., curso Mecánica de Suelos I, FIC–UNI; carta de plasticidad de Casagrande ASTM D2487 y material docente del proyecto GEOCODE.
- Notebook `GEOCODE_Clasificador.ipynb` v1.5, plantilla Excel de entrada y configuración institucional del proyecto.
- `Informe_GG26-0015_M-10.pdf`, ejemplo de presentación de informe en dos páginas.
- Recomendaciones por Joseph Jhordan Arce Quinteros, 

No se ha realizado una auditoría independiente de la vigencia de las ediciones normativas. Consulta las normas aplicables si necesitas utilizar el programa con fines contractuales o profesionales.

### 17.4 Glosario

| Término | Significado |
|---|---|
| SUCS | Sistema Unificado de Clasificación de Suelos |
| AASHTO | Sistema de clasificación de materiales para fines viales |
| P4, P10, P40, P200 | Porcentajes pasantes de los tamices respectivos |
| LL, LP, IP | Límite líquido, límite plástico e índice plástico |
| NP | No plástico, según ensayo |
| D10, D30, D60 | Diámetros asociados a los porcentajes pasantes respectivos |
| Cu, Cc | Coeficientes de uniformidad y curvatura |
| IG | Índice de grupo AASHTO |
| pp | Puntos porcentuales |
| SVG, PNG | Formatos de imagen vectorial y rasterizada, respectivamente |
| JSON | Formato estructurado de datos y configuración |
| Typst | Lenguaje y compilador de composición documental |

### 17.5 Integridad del código documentado

El manual reproduce el código completo de las siete celdas Python del notebook recibido, que contiene 15 celdas en total. Identificación del archivo fuente: `GEOCODE_Clasificador(1).ipynb` (nombre de distribución recomendado: `GEOCODE_Clasificador.ipynb`).

SHA-256 del notebook documentado:

```text
fb04327999632be41b54e213ce1352b2031ac1ef44fae4447cf974ef61f6608a
```

La documentación no modifica el código fuente, el Excel, la configuración ni las reglas de clasificación.

---

**Clasificador SUCS-AASHTO v1.5 — precisión decimal** · GEOGROUP, FIC–UNI  
Documentación original: Tomy Brayan Tanta Verastegui.
Contacto institucional: geogrupo@uni.edu.pe.
