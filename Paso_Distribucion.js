// =================================================================================
// LÓGICA DE DISTRIBUCIÓN A HOJAS DE TRABAJO
// =================================================================================

/**
 * ACCIÓN 3: Distribuye datos del consolidado final a las hojas de trabajo de seguimiento.
 * Configurar en un activador para la actualización diaria (Ejecutar después de la actualización del consolidado final).
 */
function Paso3_DistribuirAHojasTrabajo() {
  Logger.log("--- [PASO 3] INICIANDO DISTRIBUCIÓN A PLANILLAS DE SEGUIMIENTO ---");
  try {
    // Cargar la base de datos de contactabilidad en memoria
    const mapaContactos = new Map();
    // Apunta a la hoja correcta "BD Contact Limpia".
    const hojaContactos = SpreadsheetApp.openById(ID_BASE_CONTACTABILIDAD).getSheetByName("BD Contact Limpia");
    if (hojaContactos && hojaContactos.getLastRow() > 1) {
      const datosContactos = hojaContactos.getRange(2, 1, hojaContactos.getLastRow() - 1, 4).getValues(); 
      datosContactos.forEach(fila => {
        const run = fila[0] ? fila[0].toString().trim() : null; 
        if (run) {
          mapaContactos.set(run, {
            fonoFijo: fila[1] || '',  
            fonoMovil: fila[2] || '', 
            email: fila[3] || ''      
          });
        }
      });
      Logger.log(`Base de contactabilidad cargada con ${mapaContactos.size} registros.`);
    } else {
      Logger.log(`No se pudo encontrar la hoja "BD Contact Limpia" o está vacía. Se continuará sin datos de contacto.`);
    }

    const hojaConsolidado = SpreadsheetApp.openById(ID_CONSOLIDADO_FINAL).getSheetByName(NOMBRE_HOJA_FINAL);
    if (hojaConsolidado.getLastRow() <= 1) {
      Logger.log("No hay datos en el consolidado final para distribuir. Proceso omitido.");
      return;
    }

    // --- SISTEMA ANTI-REBOTE ---
    // Recolectamos los IDs de los casos que ya migraron a especialidades para no tratarlos como "de C.A."
    const idsYaMigrados = new Set();
    const especialidadesNuevas = ["DIABETES", "TRAUMATOLOGIA", "GASTROENTEROLOGIA", "ENDOSCOPIA", "UROLOGIA", "REUMATOLOGIA", "OTORRINO"];
    especialidadesNuevas.forEach(esp => {
      try {
        const conf = CONFIG_PLANILLAS_SEGUIMIENTO[esp];
        if(!conf || !conf.id || conf.id.includes("PON_AQUI")) return; 
        const hojaEsp = SpreadsheetApp.openById(conf.id).getSheetByName(conf.nombreHoja);
        if (hojaEsp && hojaEsp.getLastRow() > 1) {
           const headers = hojaEsp.getRange(1, 1, 1, hojaEsp.getLastColumn()).getValues()[0];
           const idxId = headers.indexOf(HEADER_ID_UNICO);
           if (idxId > -1) {
             const ids = hojaEsp.getRange(2, idxId + 1, hojaEsp.getLastRow() - 1, 1).getValues();
             ids.forEach(r => { if(r[0]) idsYaMigrados.add(String(r[0])); });
           }
        }
      } catch(e) { /* ignorar planillas no creadas */ }
    });
    Logger.log(`Sistema Anti-Rebote: Se detectaron ${idsYaMigrados.size} casos gestionados en nuevas especialidades.`);
    // ----------------------------------

    const datosOrigen = hojaConsolidado.getDataRange().getValues();
    const encabezadosOrigen = datosOrigen.shift();
    const mapaColumnasOrigen = crearMapaColumnas(encabezadosOrigen);

    for (const key in CONFIG_PLANILLAS_SEGUIMIENTO) {
      const config = CONFIG_PLANILLAS_SEGUIMIENTO[key];
      Logger.log(`\nProcesando destino: ${key}`);

      // 1. Filtrar los datos del consolidado que corresponden a este destino
      const datosFiltrados = datosOrigen.filter(fila => {

      // --- INICIO DE FILTROS GLOBALES DE EXCLUSIÓN ---

        const quitarTildes = (str) => str.normalize("NFD").replace(/[\u0300-\u036f]/g, "");

        const codigoFiltro = String(fila[mapaColumnasOrigen['CODIGO DE PRESTACION']] || '').trim();
        const prestacionFiltro = String(fila[mapaColumnasOrigen['PROCEDIMIENTO']] || fila[mapaColumnasOrigen['TIPO CONSULTA']] || fila[mapaColumnasOrigen['CIRUGÍA']] || fila[mapaColumnasOrigen['OTRA PRESTACIÓN']] || '');
        const obsFiltro = String(fila[mapaColumnasOrigen['OBSERVACIONES']] || '');
        const comFiltro = String(fila[mapaColumnasOrigen['COMENTARIOS']] || '');
        
        // Función que evalúa si una celda contiene ÚNICAMENTE una palabra de exclusión
        const esExclusionEstricta = (texto) => {
            if (!texto) return false;
            const textoLimpio = quitarTildes(texto).replace(/[.,;*_\-]/g, "").trim().toUpperCase();
            if (textoLimpio === "") return false;
            
            const match = textoLimpio.match(REGLAS_EXCLUSION_GLOBAL.PATRON_REALIZADO);
            return match !== null && match[0] === textoLimpio;
        };

        if (esExclusionEstricta(obsFiltro) || esExclusionEstricta(comFiltro)) {
           return false; // Excluir esta fila
        }
        
        const textoCompleto = quitarTildes(`${codigoFiltro} ${prestacionFiltro} ${obsFiltro} ${comFiltro}`).toUpperCase();
        
        // --- FIN DE FILTROS GLOBALES DE EXCLUSIÓN ---

        const tipoPrest = String(fila[mapaColumnasOrigen['TIPO_PREST']] || '').trim();
        
        if (!config.filtro.includes(tipoPrest)) {
          return false;
        }

        // =========================================================================
        // VERIFICACIÓN DE ESTADO C.A. Y ANTI-REBOTE
        // =========================================================================
        const idUnicoOrigen = String(fila[mapaColumnasOrigen[HEADER_ID_UNICO]]);
        const estadoCaso = String(fila[mapaColumnasOrigen['ESTADO']] || '').trim();
        const obsCaso = String(fila[mapaColumnasOrigen['OBS SEGUIMIENTO']] || '').trim();
        const histCaso = String(fila[mapaColumnasOrigen['HISTORIAL DE SEGUIMIENTO']] || '').trim();
        const fechaRev = String(fila[mapaColumnasOrigen['FECHA REVISIÓN']] || '').trim();

        // Si tiene algún dato, asumimos que C.A. ya lo estaba trabajando
        let estaEnProcesoCA = (estadoCaso !== '' || obsCaso !== '' || histCaso !== '' || fechaRev !== '');

        // Excepción: Si el caso YA ESTÁ en la especialidad, no cuenta como "En proceso por CA"
        if (idsYaMigrados.has(idUnicoOrigen)) {
            estaEnProcesoCA = false;
        }

        // =========================================================================
        // ETIQUETADO DE ESPECIALIDADES
        // =========================================================================
        
        const esTipo2 = tipoPrest === "2.-CONSULTA REPETIDA O CONTROL";
        const esTipo3 = tipoPrest === "3.-PROCEDIMIENTO";

        const esDiabetes = esTipo2 && evaluarPalabrasClave(textoCompleto, FILTROS_ESPECIALIDADES.DIABETES_CONSULTA);
        const esTraumatologia = esTipo2 && evaluarPalabrasClave(textoCompleto, FILTROS_ESPECIALIDADES.TRAUMATOLOGIA_CONSULTA);
        const esGastro = esTipo2 && evaluarPalabrasClave(textoCompleto, FILTROS_ESPECIALIDADES.GASTRO_CONSULTA);
        const esUrologiaConsulta = esTipo2 && evaluarPalabrasClave(textoCompleto, FILTROS_ESPECIALIDADES.UROLOGIA_CONSULTA);
        const esReumatologiaConsulta = esTipo2 && evaluarPalabrasClave(textoCompleto, FILTROS_ESPECIALIDADES.REUMATOLOGIA_CONSULTA);
        const esOtorrinoConsulta = esTipo2 && evaluarPalabrasClave(textoCompleto, FILTROS_ESPECIALIDADES.OTORRINO_CONSULTA);

        const reglaTextoProc = quitarTildes(prestacionFiltro).toUpperCase().includes('(MED. NUCLEAR)');
        const reglaTextoPET = textoCompleto.includes('PET-CT') || /\bPET\b/.test(textoCompleto);
        const esMedNuclear = esTipo3 && (reglaTextoProc || reglaTextoPET);
        
        const evaluacionImg = esTipo3 ? evaluarPrestacionParaImagenologia(textoCompleto, codigoFiltro) : {esImagenologia: false};
        const esImagenologia = esTipo3 && evaluacionImg.esImagenologia && !esMedNuclear;

        const esEndoscopia = esTipo3 && evaluarPalabrasClave(textoCompleto, FILTROS_ESPECIALIDADES.ENDOSCOPIA_PROC);
        const esUrologiaProc = esTipo3 && evaluarPalabrasClave(textoCompleto, FILTROS_ESPECIALIDADES.UROLOGIA_PROC);
        const esReumatologiaProc = esTipo3 && evaluarPalabrasClave(textoCompleto, FILTROS_ESPECIALIDADES.REUMATOLOGIA_PROC);
        const esOtorrinoProc = esTipo3 && evaluarPalabrasClave(textoCompleto, FILTROS_ESPECIALIDADES.OTORRINO_PROC);

        // =========================================================================
        // ENRUTAMIENTO Y EXCLUSIONES
        // =========================================================================
        
        switch (key) {
            // --- SERVICIOS ESPECÍFICOS ---
            case "DIABETES": return esDiabetes && !estaEnProcesoCA;
            case "TRAUMATOLOGIA": return esTraumatologia && !estaEnProcesoCA; 
            case "GASTROENTEROLOGIA": return esGastro && !estaEnProcesoCA;
            case "ENDOSCOPIA": return esEndoscopia && !estaEnProcesoCA;
            case "IMAGENOLOGIA": return esImagenologia; 
            case "MED_NUCLEAR": return esMedNuclear;
            
            // Servicios que abarcan tanto Tipo 2 como Tipo 3
            case "UROLOGIA": return (esUrologiaConsulta || esUrologiaProc) && !estaEnProcesoCA;
            case "REUMATOLOGIA": return (esReumatologiaConsulta || esReumatologiaProc) && !estaEnProcesoCA;
            case "OTORRINO": return (esOtorrinoConsulta || esOtorrinoProc) && !estaEnProcesoCA;

            // --- LISTAS GENERALES (TIPO 2 y 3) ---
            case "2": 
                const esEspecialidadTipo2 = esDiabetes || esTraumatologia || esGastro || esUrologiaConsulta || esReumatologiaConsulta || esOtorrinoConsulta;
                if (esEspecialidadTipo2 && estaEnProcesoCA) return true; 
                if (esEspecialidadTipo2 && !estaEnProcesoCA) return false; 
                return true; 

            case "3":
                if (esImagenologia || esMedNuclear) return false;
                
                const esEspecialidadTipo3 = esEndoscopia || esUrologiaProc || esReumatologiaProc || esOtorrinoProc;
                if (esEspecialidadTipo3 && estaEnProcesoCA) return true; 
                if (esEspecialidadTipo3 && !estaEnProcesoCA) return false; 
                return true; 

            // --- RESTO DE LOS TIPOS (1, 4, 5, 6, 7) ---
            default:
                return true; 
        }

      });

      if (datosFiltrados.length === 0) {
        Logger.log(`  -> No se encontraron filas para este destino.`);
        continue;
      }
      Logger.log(`  -> Se encontraron ${datosFiltrados.length} filas.`);

      const datosMapeados = datosFiltrados.map(fila => mapearFilaParaSeguimiento(fila, mapaColumnasOrigen, mapaContactos));

      actualizarHojaSeguimiento(config.id, config.nombreHoja, datosMapeados);
    }

  } catch (e) {
    Logger.log(`ERROR en Paso3_DistribuirAHojasTrabajo: ${e.message}\nStack: ${e.stack}`);
  }
  Logger.log("--- [PASO 3] DISTRIBUCIÓN A PLANILLAS DE SEGUIMIENTO FINALIZADA ---");
}

/**
 * Función auxiliar para mapear una fila del consolidado al formato de seguimiento.
 */
function mapearFilaParaSeguimiento(filaConsolidado, mapaColumnas, mapaContactos) {

  const runCrudo = filaConsolidado[mapaColumnas['RUN']];
  const run = (runCrudo || '').toString().trim(); 
  let dv = filaConsolidado[mapaColumnas['DV']] || ''; 

  if ((dv === '' || dv === null) && run !== '') {
    dv = calcularDV(run);
  }
  
  const tipoPrest = String(filaConsolidado[mapaColumnas['TIPO_PREST']] || '').trim();
  const contacto = mapaContactos.get(run) || { fonoFijo: '', fonoMovil: '', email: '' };
  
  let prestacion;
  switch (tipoPrest) {
    case "1.-CONSULTA MEDICA":
    case "2.-CONSULTA REPETIDA O CONTROL":
      prestacion = filaConsolidado[mapaColumnas['TIPO CONSULTA']]; break;
    case "3.-PROCEDIMIENTO":
      prestacion = filaConsolidado[mapaColumnas['PROCEDIMIENTO']]; break;
    case "4.-QUIRURGICO":
    case "5.-QUIRURGICO COMPLEJO":
      prestacion = filaConsolidado[mapaColumnas['CIRUGÍA']]; break;
    case "6.-HOSPITALIZACION":
    case "7.-EXAMENES":
      prestacion = filaConsolidado[mapaColumnas['OTRA PRESTACIÓN']]; break;
    default:
      prestacion = '';
  }

  return [
    filaConsolidado[mapaColumnas['ARCHIVO ORIGEN']] || '',      
    run, 
    dv,              
    filaConsolidado[mapaColumnas['Id Caso']] || '',             
    filaConsolidado[mapaColumnas['No de casos']] || '',         
    filaConsolidado[mapaColumnas['Fecha de Edición']] || '',    
    filaConsolidado[mapaColumnas['NOMBRE COMPLETO']] || '',     
    tipoPrest || '',                                            
    prestacion || '',                                           
    filaConsolidado[mapaColumnas['CODIGO DE PRESTACION']] ? "'" + String(filaConsolidado[mapaColumnas['CODIGO DE PRESTACION']]).replace(/^['"]+/, '') : '',
    filaConsolidado[mapaColumnas['FECHA DE ENTRADA']] || '',    
    filaConsolidado[mapaColumnas['OBSERVACIONES']] || '',       
    filaConsolidado[mapaColumnas['COMENTARIOS']] || '',
    contacto.fonoFijo, 
    contacto.fonoMovil, 
    contacto.email, 
    
    filaConsolidado[mapaColumnas['FECHA REVISIÓN']] || '',
    filaConsolidado[mapaColumnas['FECHA DE CITACIÓN']] || '',   
    filaConsolidado[mapaColumnas['HORA DE CITACIÓN']] || '',
    filaConsolidado[mapaColumnas['ESTADO']] || '', 
    filaConsolidado[mapaColumnas['OBS SEGUIMIENTO']] || '', 
    filaConsolidado[mapaColumnas['HISTORIAL DE SEGUIMIENTO']] || '', 
    
    filaConsolidado[mapaColumnas[HEADER_ID_UNICO]] || '',
    filaConsolidado[mapaColumnas[HEADER_HASH]] || ''           
  ];
}

/**
 * Función auxiliar que actualiza una hoja de destino de forma incremental.
 * AHORA INCLUYE LÓGICA DE AUTO-RESTAURACIÓN (SELF-HEALING)
 */
function actualizarHojaSeguimiento(idPlanilla, nombreHoja, datosParaEscribir) {
  try {
    const hojaDestino = SpreadsheetApp.openById(idPlanilla).getSheetByName(nombreHoja);
    asegurarEncabezados(hojaDestino, ENCABEZADOS_SEGUIMIENTO);

    const indiceId = ENCABEZADOS_SEGUIMIENTO.indexOf(HEADER_ID_UNICO);
    const indiceHash = ENCABEZADOS_SEGUIMIENTO.indexOf(HEADER_HASH);
    const indicesRetorno = COLUMNAS_DE_RETORNO.map(h => ENCABEZADOS_SEGUIMIENTO.indexOf(h));
    
    const mapaExistente = new Map();
    if (hojaDestino.getLastRow() > 1) {
      hojaDestino.getRange(2, 1, hojaDestino.getLastRow() - 1, hojaDestino.getLastColumn()).getValues()
        .forEach((fila, i) => {
          const id = fila[indiceId];
          if (id) mapaExistente.set(id, { fila: fila, numeroFila: i + 2 });
        });
    }

    const filasParaAgregar = [];
    const filasParaActualizar = [];

    // Pequeña función para detectar celdas realmente vacías
    const esVacio = (val) => val === "" || val === null || val === undefined || String(val).trim() === "";

    datosParaEscribir.forEach(nuevaFila => {
      const idUnico = nuevaFila[indiceId];
      if (mapaExistente.has(idUnico)) {
        const infoExistente = mapaExistente.get(idUnico);
        const hashViejo = infoExistente.fila[indiceHash];
        const hashNuevo = nuevaFila[indiceHash];

        let necesitaActualizar = false;
        let filaFinal = [...nuevaFila]; // Usamos de base la data nueva del Consolidado

        if (hashNuevo !== hashViejo) {
          necesitaActualizar = true;
          indicesRetorno.forEach(indice => {
            // Regla de Oro 1: Si CA tiene algo escrito localmente, SIEMPRE lo respetamos.
            if (!esVacio(infoExistente.fila[indice])) {
              filaFinal[indice] = infoExistente.fila[indice]; 
            }
            // Regla de Restauración: Si CA lo tenía vacío, filaFinal ya conserva la data fresca del Consolidado.
          });
        } else {
          // Si el hash es igual, los datos médicos base no cambiaron. 
          // Pero revisaremos si la hoja local perdió su seguimiento (ej. se borró accidentalmente)
          filaFinal = [...infoExistente.fila]; // Base es la hoja local
          let perdioSeguimiento = false;
          
          indicesRetorno.forEach(indice => {
            if (esVacio(infoExistente.fila[indice]) && !esVacio(nuevaFila[indice])) {
              // Si local está vacío pero Consolidado lo recuerda, ¡Restaurar!
              filaFinal[indice] = nuevaFila[indice]; 
              perdioSeguimiento = true;
            }
          });
          
          if (perdioSeguimiento) {
            necesitaActualizar = true;
          }
        }

        if (necesitaActualizar) {
          filasParaActualizar.push({ numeroFila: infoExistente.numeroFila, data: filaFinal });
        }
      } else {
        filasParaAgregar.push(nuevaFila);
      }
    });

    if (filasParaActualizar.length > 0) {
      Logger.log(`  -> Actualizando/Restaurando ${filasParaActualizar.length} filas.`);
      filasParaActualizar.forEach(item => {
        hojaDestino.getRange(item.numeroFila, 1, 1, item.data.length).setValues([item.data]);
      });
    }
    if (filasParaAgregar.length > 0) {
      Logger.log(`  -> Agregando ${filasParaAgregar.length} filas nuevas.`);
      hojaDestino.getRange(hojaDestino.getLastRow() + 1, 1, filasParaAgregar.length, filasParaAgregar[0].length).setValues(filasParaAgregar);
    }

  } catch (e) {
    Logger.log(`ERROR al actualizar la hoja ${nombreHoja} (ID: ${idPlanilla}): ${e.message}`);
  }
}

/**
 * Función que escanea las planillas de especialidad y borra los casos ya migrados de las listas 2 y 3.
 */
function limpiarListasGenerales() {
  Logger.log("--- INICIANDO LIMPIEZA DE LISTAS GENERALES ---");
  const idsMigrados = new Set();
  const especialidadesNuevas = ["DIABETES", "TRAUMATOLOGIA", "GASTROENTEROLOGIA", "ENDOSCOPIA", "UROLOGIA", "REUMATOLOGIA", "OTORRINO", "IMAGENOLOGIA", "MED_NUCLEAR"];

  especialidadesNuevas.forEach(esp => {
    try {
      const conf = CONFIG_PLANILLAS_SEGUIMIENTO[esp];
      if(!conf || !conf.id || conf.id.includes("PON_AQUI")) return;
      const hojaEsp = SpreadsheetApp.openById(conf.id).getSheetByName(conf.nombreHoja);
      if (hojaEsp && hojaEsp.getLastRow() > 1) {
         const data = hojaEsp.getDataRange().getValues();
         const idIdx = data[0].indexOf(HEADER_ID_UNICO);
         if (idIdx > -1) {
           for(let i=1; i<data.length; i++) {
             if(data[i][idIdx]) idsMigrados.add(String(data[i][idIdx]));
           }
         }
      }
    } catch(e) { }
  });

  if (idsMigrados.size === 0) return 0;

  let totalEliminados = 0;
  const listasGenerales = ["2", "3"]; 

  listasGenerales.forEach(listaKey => {
    try {
      const conf = CONFIG_PLANILLAS_SEGUIMIENTO[listaKey];
      if(!conf || !conf.id || conf.id.includes("PON_AQUI")) return;
      const hojaGen = SpreadsheetApp.openById(conf.id).getSheetByName(conf.nombreHoja);
      if (hojaGen && hojaGen.getLastRow() > 1) {
        const data = hojaGen.getDataRange().getValues();
        const headers = data[0];
        const idIdx = headers.indexOf(HEADER_ID_UNICO);

        if (idIdx === -1) return;

        let eliminadosHoja = 0;
        for (let i = data.length - 1; i >= 1; i--) {
          const id = String(data[i][idIdx]);
          if (id && idsMigrados.has(id)) {
            hojaGen.deleteRow(i + 1); 
            eliminadosHoja++;
          }
        }
        totalEliminados += eliminadosHoja;
      }
    } catch (e) {
      Logger.log(`Error limpiando lista ${listaKey}: ${e.message}`);
    }
  });

  Logger.log(`Limpieza finalizada. Total filas eliminadas: ${totalEliminados}`);
  return totalEliminados;
}