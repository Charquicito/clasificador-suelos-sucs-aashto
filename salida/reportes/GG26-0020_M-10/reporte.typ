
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

// =========================================================================
// CONDICIONALES SUCS PARA SUELOS GRUESOS (GRAVA G O ARENA S, P200 < 50%)
// Y SUELOS FINOS (P200 >= 50%) SEGÚN PORCENTAJE DE FINOS (ASTM D2487):
//
// - CASO 1 (Finos < 5%): Grava o arena limpia (GW, GP, SW, SP).
//   Evalúa gradación mediante Cu y Cc. Muestra SOLO Curva Granulométrica
//   (duplicada: formato pequeño en Hoja 1 y formato grande horizontal en Hoja 2).
// - CASO 2 (5% <= Finos <= 12%): Grava o arena con finos (símbolo dual).
//   Evalúa Cu, Cc y plasticidad. Muestra ambos gráficos: Carta de Plasticidad
//   en Hoja 1 y Curva Granulométrica en formato grande horizontal en Hoja 2.
// - CASO 3 (Finos > 12%): Grava o arena con abundantes finos (GM, GC, SM, SC,
//   GC-GM, SC-SM) o suelos finos (P200 >= 50%). Cu y Cc no aplican. Muestra
//   únicamente Carta de Plasticidad en Hoja 1 (reporte de 1 sola hoja).
// =========================================================================
#let es_caso_1_solo_granulometria = p200_sucs == none or p200_sucs < 5
#let es_caso_2_doble_grafica = es_suelo_grueso_sucs and p200_sucs >= 5 and p200_sucs <= 12
#let es_caso_3_solo_plasticidad = not es_caso_1_solo_granulometria and not es_caso_2_doble_grafica
#let mostrar_hoja_2_horizontal = es_caso_1_solo_granulometria or es_caso_2_doble_grafica

// Nota explicativa de coeficientes Cu y Cc según el caso de suelo grueso SUCS
#let nota_sucs_tabla = if es_suelo_grueso_sucs {
  if datos.base_sucs.nota_coeficientes != "" {
    // Incluye mensajes de Caso 2 ([5% - 12%]), Caso 3 (> 12%) o pendiente
    datos.base_sucs.nota_coeficientes
  } else if es_caso_1_solo_granulometria {
    // Caso 1 (< 5%): solo granulometría con evaluación de Cu y Cc
    "Finos < 5 %: Cu y Cc aplican (solo curva granulométrica)."
  } else {
    ""
  }
} else {
  ""
}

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

      // Comentario de criterio SUCS para suelos gruesos (<5%, 5%-12%, >12%)
      ..if nota_sucs_tabla != "" {
        (table.cell(colspan: 4, align: left, inset: 2.5pt)[
          #text(size: 7pt)[#nota_sucs_tabla]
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

// =========================================================================
// GRÁFICA EN HOJA 1 (VERTICAL A4 - FORMATO PEQUEÑO)
// - CASO 1 (Finos < 5%): Muestra Curva Granulométrica en formato pequeño
// - CASO 2 (5% <= Finos <= 12%) y CASO 3 (Finos > 12%): Muestra Carta de Plasticidad
// =========================================================================
#let alto_grafico = 7.6cm
#table(
  columns: (1fr,),
  stroke: 0.6pt + black,
  inset: 0pt,
  ..if es_caso_1_solo_granulometria {
    // CASO 1: Suelo grueso limpio (< 5% finos) -> Curva granulométrica pequeña en Hoja 1
    (
      table.cell(fill: gris_titulo, inset: 3.5pt, align: center)[
        #strong(if datos.base_sucs.normalizada [CURVA GRANULOMÉTRICA (BASE SUCS)] else [CURVA GRANULOMÉTRICA])
      ],
      align(center)[
        #box(height: alto_grafico, width: 100%, inset: 3pt)[
          #image("curva_granulometrica.svg", width: 100%, height: 100%, fit: "contain")
        ]
      ],
    )
  } else {
    // CASO 2 (5% - 12% finos) y CASO 3 (> 12% finos) -> Carta de plasticidad en Hoja 1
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
// HOJA 2 (HORIZONTAL A4): CURVA GRANULOMÉTRICA EN FORMATO GRANDE (IMPRESIÓN)
// - CASO 1 (Finos < 5%): Segunda aparición de la curva granulométrica en grande
// - CASO 2 (5% <= Finos <= 12%): Segunda gráfica complementaria a la Carta de Plasticidad
// - CASO 3 (Finos > 12%): No se genera esta segunda hoja
// =========================================================================
#if mostrar_hoja_2_horizontal {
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
      table.cell(fill: gris_titulo, inset: 3.5pt, align: center)[
        #strong(if datos.base_sucs.normalizada [CURVA GRANULOMÉTRICA (BASE SUCS)] else [CURVA GRANULOMÉTRICA])
      ],
      align(center)[
        #box(height: 10.6cm, width: 100%, inset: 3pt)[
          #image("curva_granulometrica.svg", width: 100%, height: 100%, fit: "contain")
        ]
      ],
    )
  ]
}
