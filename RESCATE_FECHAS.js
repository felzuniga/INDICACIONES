function Util_ReprocesarFechasEnIntermedio() {
  // Ejecutar UNA SOLA VEZ para corregir fechas en consolidados intermedios sin tocar el Final
  Logger.log("--- Reprocesando fechas en consolidados intermedios ---");
  
  const configs = [
    { tipo: "Cajas", idCarpeta: ID_CARPETA_MADRE_CAJAS, idConsolidado: ID_CONSOLIDADO_CAJAS, nombreHoja: NOMBRE_HOJA_CAJAS },
    { tipo: "TI",    idCarpeta: ID_CARPETA_MADRE_TI,    idConsolidado: ID_CONSOLIDADO_TI,    nombreHoja: NOMBRE_HOJA_TI }
  ];

  configs.forEach(cfg => {
    const hojaDestino = SpreadsheetApp.openById(cfg.idConsolidado).getSheetByName(cfg.nombreHoja);
    if (!hojaDestino) { Logger.log(`No se encontró ${cfg.nombreHoja}`); return; }

    // Leer mapa actual (id → número de fila)
    const encabezados = hojaDestino.getRange(1, 1, 1, hojaDestino.getLastColumn()).getValues()[0];
    const indiceId = encabezados.indexOf(HEADER_ID_UNICO);
    const mapaFilas = new Map();
    if (hojaDestino.getLastRow() > 1) {
      hojaDestino.getRange(2, 1, hojaDestino.getLastRow() - 1, hojaDestino.getLastColumn())
        .getValues().forEach((fila, i) => {
          if (fila[indiceId]) mapaFilas.set(fila[indiceId], i + 2);
        });
    }

    // Reprocesar todas las planillas origen
    const carpetaMadre = DriveApp.getFolderById(cfg.idCarpeta);
    const subcarpetas = carpetaMadre.getFolders();
    const todasLasFilasNuevas = new Map();

    while (subcarpetas.hasNext()) {
      const subcarpeta = subcarpetas.next();
      const archivos = subcarpeta.getFilesByType(MimeType.GOOGLE_SHEETS);
      while (archivos.hasNext()) {
        const archivo = archivos.next();
        const datos = obtenerDatosConHash(archivo.getId());
        if (datos) datos.forEach(fila => todasLasFilasNuevas.set(fila[indiceId], fila));
      }
    }

    // Sobreescribir SOLO las filas que ya existen en el intermedio
    let corregidas = 0;
    todasLasFilasNuevas.forEach((filaNueva, id) => {
      if (mapaFilas.has(id)) {
        const numFila = mapaFilas.get(id);
        hojaDestino.getRange(numFila, 1, 1, filaNueva.length).setValues([filaNueva]);
        corregidas++;
      }
    });

    Logger.log(`${cfg.tipo}: ${corregidas} filas corregidas en el intermedio.`);
  });

  // Ahora propagar al Final
  Logger.log("Propagando al Consolidado Final...");
  actualizarConsolidadoFinal();
  Logger.log("--- Reprocesamiento completado ---");
}

function Util_ReprocesarFechasEnFinal() {
  // Ejecutar UNA SOLA VEZ para corregir fechas en el Consolidado Final
  // preservando columnas de seguimiento (ESTADO, OBS, HISTORIAL, etc.)
  Logger.log("--- Reprocesando fechas en Consolidado Final ---");

  const hojaFinal = SpreadsheetApp.openById(ID_CONSOLIDADO_FINAL).getSheetByName(NOMBRE_HOJA_FINAL);
  const hojaCajas = SpreadsheetApp.openById(ID_CONSOLIDADO_CAJAS).getSheetByName(NOMBRE_HOJA_CAJAS);
  const hojaTI    = SpreadsheetApp.openById(ID_CONSOLIDADO_TI).getSheetByName(NOMBRE_HOJA_TI);

  // 1. Construir mapa de fuentes intermedias: id → fila completa
  const encIntermedios = hojaCajas.getRange(1, 1, 1, hojaCajas.getLastColumn()).getValues()[0];
  const indiceIdInter  = encIntermedios.indexOf(HEADER_ID_UNICO);

  const mapFuentes = new Map();
  [hojaCajas, hojaTI].forEach(hoja => {
    if (hoja.getLastRow() > 1) {
      hoja.getRange(2, 1, hoja.getLastRow() - 1, hoja.getLastColumn())
        .getValues().forEach(fila => {
          if (fila[indiceIdInter]) mapFuentes.set(fila[indiceIdInter], fila);
        });
    }
  });
  Logger.log(`Fuentes intermedias cargadas: ${mapFuentes.size} registros`);

  // 2. Leer el Final completo
  const rango = hojaFinal.getDataRange();
  const valores = rango.getValues();
  const encFinal     = valores[0];
  const indiceIdFinal = encFinal.indexOf(HEADER_ID_UNICO);
  const numColsOrigen = ENCABEZADOS_INTERMEDIOS.length;

  // Índices de columnas de fecha dentro de ENCABEZADOS_INTERMEDIOS (0-based)
  // Posición destino 4 = Fecha Edición, 13 = Fecha Entrada, 14 = Fecha Citación
  const INDICES_FECHA_EN_FILA = [
    ENCABEZADOS_INTERMEDIOS.indexOf('Fecha de Edición'),
    ENCABEZADOS_INTERMEDIOS.indexOf('FECHA DE ENTRADA'),
    ENCABEZADOS_INTERMEDIOS.indexOf('FECHA DE CITACIÓN')
  ].filter(i => i !== -1);

  Logger.log(`Índices de fecha en encabezados: ${JSON.stringify(INDICES_FECHA_EN_FILA)}`);

  // 3. Para cada fila del Final, si tiene fecha vacía y la fuente tiene fecha → corregir
  let corregidas = 0;
  for (let i = 1; i < valores.length; i++) {
    const idUnico = valores[i][indiceIdFinal];
    if (!idUnico || !mapFuentes.has(idUnico)) continue;

    const filaFuente = mapFuentes.get(idUnico);
    let modificada = false;

    INDICES_FECHA_EN_FILA.forEach(idx => {
      const valorFinal  = valores[i][idx];
      const valorFuente = filaFuente[idx];

      // Solo corregir si el Final está vacío y la fuente tiene valor
      const finalVacio  = valorFinal === '' || valorFinal === null || valorFinal === undefined;
      const fuenteTiene = valorFuente !== '' && valorFuente !== null && valorFuente !== undefined;

      if (finalVacio && fuenteTiene) {
        valores[i][idx] = valorFuente;
        modificada = true;
      }
    });

    // También actualizar el hash para que quede sincronizado
    if (modificada) {
      valores[i][encFinal.indexOf(HEADER_HASH)] = filaFuente[indiceIdInter !== -1 ? 
        encIntermedios.indexOf(HEADER_HASH) : encFinal.indexOf(HEADER_HASH)];
      corregidas++;
    }
  }

  Logger.log(`Filas a corregir: ${corregidas}`);

  if (corregidas > 0) {
    rango.setValues(valores);
    Logger.log(`Se corrigieron ${corregidas} filas en el Consolidado Final.`);
  } else {
    Logger.log("No se encontraron filas con fechas vacías que corregir.");
  }

  Logger.log("--- Reprocesamiento del Final completado ---");
}