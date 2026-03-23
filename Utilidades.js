// =================================================================================
// FUNCIONES AUXILIARES Y DE UTILIDAD
// =================================================================================

/**
 * Asegura que la hoja tenga los encabezados correctos. Si no, los restaura.
 */
function asegurarEncabezados(hoja, encabezados) {
  if (
    hoja.getLastRow() === 0 ||
    hoja.getRange(1, 1, 1, encabezados.length).getValues()[0].join('') !== encabezados.join('')
  ) {
    Logger.log("¡Encabezados no encontrados o corruptos! Restaurando...");
    hoja.clear();
    hoja.getRange(1, 1, 1, encabezados.length).setValues([encabezados]).setFontWeight("bold");
    SpreadsheetApp.flush();
  }
}

/**
 * Verifica la integridad de las columnas de seguimiento del consolidado final.
 */
function verificarEstructuraConsolidadoFinal() {
  const hojaFinal = SpreadsheetApp.openById(ID_CONSOLIDADO_FINAL).getSheetByName(NOMBRE_HOJA_FINAL);
  if (!hojaFinal) {
    Logger.log("ERROR: No se encontró la hoja del consolidado final");
    return;
  }
  const encabezadosActuales = hojaFinal.getRange(1, 1, 1, hojaFinal.getLastColumn()).getValues()[0];
  Logger.log("=== ESTRUCTURA DEL CONSOLIDADO FINAL ===");
  Logger.log(`Total de columnas: ${encabezadosActuales.length}`);
  Logger.log(`Columnas esperadas: ${ENCABEZADOS_FINALES.length}`);
  ENCABEZADOS_FINALES.forEach((columna, index) => {
    const actual = encabezadosActuales[index] || "[NO EXISTE]";
    const coincide = columna === actual ? "✅" : "❌";
    Logger.log(`${coincide} Columna ${index + 1}: "${columna}" ${coincide === "❌" ? `(actual: "${actual}")` : ""}`);
  });
  const indiceHoraAsignada = encabezadosActuales.indexOf('HORA ASIGNADA');
  if (indiceHoraAsignada > -1) {
    Logger.log(`\nColumnas de seguimiento empiezan en: ${indiceHoraAsignada + 1}`);
    Logger.log("Columnas de seguimiento encontradas:");
    for (let i = indiceHoraAsignada; i < encabezadosActuales.length; i++) {
      Logger.log(`  - ${encabezadosActuales[i]}`);
    }
  }
}

/**
 * Busca la última fila con datos válidos según reglas de negocio.
 */
function encontrarUltimaFilaConDatosReales(sheet) {
  try {
    const rangoCompleto = sheet.getDataRange();
    const todosLosValores = rangoCompleto.getValues();
    const encabezados = todosLosValores.shift();
    // Índices de columnas clave
    const indiceRUN = encabezados.indexOf("RUN");
    const indiceNombre = encabezados.indexOf("NOMBRE COMPLETO");
    const indiceTipoPrest = encabezados.indexOf("TIPO_PREST");
    const indicePrestaMin1y2 = encabezados.indexOf("TIPO CONSULTA\n\n\nPRESTA_MIN\nTIPO=1 Y 2");
    const indicePrestaMin3 = encabezados.indexOf("PRESTA_MIN\nTIPO=3");
    const indicePrestaMin4 = encabezados.indexOf("PRESTA_MIN\nTIPO=4");
    const indiceOtroPresta = encabezados.indexOf("OTRO PRESTA_MIN");
    // Revisa desde la última fila hacia arriba
    for (let i = todosLosValores.length - 1; i >= 0; i--) {
      const filaActual = todosLosValores[i];
      if (filaActual.join("").trim() === "") continue;
      // Verifica si existe al menos un dato de prestación
      const tieneTipoPrest = filaActual[indiceTipoPrest] && String(filaActual[indiceTipoPrest]).trim() !== '';
      const tienePresta1y2 = filaActual[indicePrestaMin1y2] && String(filaActual[indicePrestaMin1y2]).trim() !== '';
      const tienePresta3 = filaActual[indicePrestaMin3] && String(filaActual[indicePrestaMin3]).trim() !== '';
      const tienePresta4 = filaActual[indicePrestaMin4] && String(filaActual[indicePrestaMin4]).trim() !== '';
      const tieneOtroPresta = filaActual[indiceOtroPresta] && String(filaActual[indiceOtroPresta]).trim() !== '';
      const tieneCualquierPrestacion = tieneTipoPrest || tienePresta1y2 || tienePresta3 || tienePresta4 || tieneOtroPresta;
      if (!tieneCualquierPrestacion) continue;
      // Si tiene prestación, comprueba si además tiene un RUN o un Nombre
      const tieneRun = filaActual[indiceRUN] && String(filaActual[indiceRUN]).trim() !== '';
      const tieneNombre = filaActual[indiceNombre] && String(filaActual[indiceNombre]).trim() !== '';
      if (tieneRun || tieneNombre) return i + 2;
    }
    return 0;
  } catch (e) {
    Logger.log(`Error en encontrarUltimaFilaConDatosReales: ${e.message}`);
    return 0;
  }
}

/**
 * Función de utilidad para crear un mapa de 'Nombre de Columna' -> 'Índice'.
 */
function crearMapaColumnas(encabezados) {
  const mapa = {};
  encabezados.forEach((col, i) => { mapa[col] = i; });
  return mapa;
}

/**
 * Función para determinar si una prestación va a imagenología
 */
function evaluarPrestacionParaImagenologia(contextoCompleto, codigoPrestacion = '') {
  const resultado = {
    esImagenologia: false,
    razonExclusion: '',
    detalles: {
      coincidePatronPrincipal: false
    }
  };

  const textoABuscar = contextoCompleto;

  if (!textoABuscar || typeof textoABuscar !== 'string' || textoABuscar.trim() === '') {
    resultado.razonExclusion = 'Contexto vacío o inválido';
    return resultado;
  }

  const codigoUpper = codigoPrestacion ? codigoPrestacion.toString().toUpperCase() : '';

  const patronPrincipal = new RegExp(FILTROS_IMAGENOLOGIA.PATRON_INCLUIR, 'i');
  resultado.detalles.coincidePatronPrincipal = patronPrincipal.test(textoABuscar);

  if (!resultado.detalles.coincidePatronPrincipal) {
    resultado.razonExclusion = 'No es una prestación de imagenología';
    return resultado;
  }

  const patronExclusion = new RegExp(FILTROS_IMAGENOLOGIA.PATRONES_EXCLUIR_UNIFICADO, 'i');
  if (patronExclusion.test(textoABuscar)) {
    resultado.razonExclusion = 'Prestación corresponde a otra especialidad (excluida)';
    return resultado;
  }

  if (FILTROS_IMAGENOLOGIA.CODIGOS_EXCLUIR_IMAGENOLOGIA.includes(codigoUpper.trim())) {
    resultado.razonExclusion = `Código excluído de Imagenología: ${codigoUpper}`;
    return resultado;
  }

  resultado.esImagenologia = true;
  resultado.razonExclusion = '';

  return resultado;
}

/**
 * Normaliza un valor de texto para una comparación segura.
 */
function normalizarTexto(valor) {
  if (valor === null || valor === undefined) {
    return "";
  }
  return String(valor).trim().replace(/\r\n|\r/g, '\n');
}

/**
 * Calcula el Dígito Verificador (DV) para un RUN usando el algoritmo Módulo 11.
 */
function calcularDV(run) {
  try {
    let runStr = String(run).replace(/[^0-9]/g, ''); // Limpiar RUN (solo números)
    if (runStr === '') return '';

    let suma = 0;
    let multiplo = 2;

    for (let i = runStr.length - 1; i >= 0; i--) {
      suma += parseInt(runStr.charAt(i), 10) * multiplo;
      multiplo++;
      if (multiplo > 7) {
        multiplo = 2;
      }
    }

    const resto = suma % 11;
    let dv = 11 - resto;

    if (dv === 11) return '0';
    if (dv === 10) return 'K';
    return String(dv);

  } catch (e) {
    Logger.log(`Error al calcular DV para ${run}: ${e.message}`);
    return ''; // Devolver vacío en caso de error
  }
}

/**
 * Verifica si un texto contiene al menos una de las palabras clave proporcionadas.
 * Útil para enrutar especialidades. Blindado contra tildes y sub-cadenas (ej. NEUROLOGIA vs UROLOGIA).
 */
function evaluarPalabrasClave(texto, arrayPalabras) {
  if (!arrayPalabras || arrayPalabras.length === 0) return false;
  
  // Función para remover tildes localmente para comparar
  const quitarTildes = (str) => str ? str.normalize("NFD").replace(/[\u0300-\u036f]/g, "") : "";
  const textoLimpio = quitarTildes(texto).toUpperCase();
  
  return arrayPalabras.some(palabra => {
    const palabraLimpia = quitarTildes(palabra).toUpperCase();
    
    // Escapar caracteres especiales de regex en la palabra clave (ej: paréntesis, slashes)
    const palabraEscapada = palabraLimpia.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    
    // Regex: Busca la palabra asegurando que NO sea parte de una palabra más grande o número.
    // (^|[^A-Z0-9]) -> Exige que antes haya el inicio de la celda o un carácter que NO sea letra/número.
    // ([^A-Z0-9]|$) -> Exige que después haya el fin de la celda o un carácter que NO sea letra/número.
    const regex = new RegExp(`(^|[^A-Z0-9])${palabraEscapada}([^A-Z0-9]|$)`, 'i');
    
    return regex.test(textoLimpio);
  });
}