// =================================================================================
// ACCIONES PRINCIPALES
// =================================================================================

/**
 * Crea el menú centralizado.
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('⚙️ Sistema Indicaciones')
    .addItem('▶️ Ejecutar Flujo Completo', 'ejecutarFlujoCompleto')
    //.addItem('Sincronizar Todo (Seguimiento e Historial)', 'iniciarSincronizacionManual')
    .addToUi();
}

/**
 * Sincroniza, Distribuye y Limpia en 1 solo clic.
 */
function ejecutarFlujoCompleto() {
  const ui = SpreadsheetApp.getUi();
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  
  const mensaje = "Esta acción ejecutará todo el ciclo de trabajo de forma automática:\n\n" +
                  "1. Sincronizará los estados hacia el Consolidado.\n" +
                  "2. Distribuirá los casos nuevos a las especialidades.\n" +
                  "3. Limpiará los duplicados de las listas generales.\n\n" +
                  "¿Deseas iniciar el proceso?";
  
  const respuesta = ui.alert('Flujo Completo de Sistema', mensaje, ui.ButtonSet.YES_NO);
  
  if (respuesta !== ui.Button.YES) {
    return; // El usuario canceló
  }

  try {
    // --- FASE 1: SINCRONIZACIÓN ---
    spreadsheet.toast('Fase 1/3: Archivando y sincronizando datos de seguimiento...', 'Proceso Iniciado', 10);
    Logger.log("--- INICIANDO FLUJO COMPLETO: FASE 1 (Sincronización) ---");
    
    archivarPendientesDiarios(); 
    let cambiosPendientes = prepararSincronizacionDeRetorno();
    if (cambiosPendientes > 0) {
      Paso4_SincronizarRetornoDeDatos();
    }

    // --- FASE 2: DISTRIBUCIÓN ---
    spreadsheet.toast('Fase 2/3: Evaluando y distribuyendo nuevos casos a especialidades...', 'En Progreso', 10);
    Logger.log("--- INICIANDO FLUJO COMPLETO: FASE 2 (Distribución) ---");
    
    Paso3_DistribuirAHojasTrabajo();

    // --- FASE 3: LIMPIEZA ---
    spreadsheet.toast('Fase 3/3: Limpiando duplicados de listas generales...', 'Casi listo', 10);
    Logger.log("--- INICIANDO FLUJO COMPLETO: FASE 3 (Limpieza) ---");
    
    let borrados = limpiarListasGenerales();

    // --- RESUMEN FINAL ---
    const resumen = `¡Proceso completado exitosamente!\n\n` +
                    `🔄 Cambios sincronizados: ${cambiosPendientes > 0 ? cambiosPendientes : 0}\n` +
                    `✅ Distribución actualizada\n` +
                    `🧹 Casos limpiados: ${borrados > 0 ? borrados : 0}`;
                    
    ui.alert('Flujo Completado', resumen, ui.ButtonSet.OK);

  } catch (e) {
    Logger.log("Error CRÍTICO en el flujo completo: " + e.message);
    ui.alert('Error en el Proceso', 'Ocurrió un error inesperado. Por favor revisa el registro (Log) de Apps Script.\n\nDetalle: ' + e.message, ui.ButtonSet.OK);
  }
}

/**
 * Inicia el proceso COMPLETO de sincronización manual:
 * 1. Archiva todos los pendientes en las hojas de seguimiento.
 * 2. Pre-chequea los cambios (incluyendo los nuevos historiales).
 * 3. Pide confirmación al usuario.
 * 4. Sincroniza todo de vuelta al Consolidado.
 */
/*
function iniciarSincronizacionManual() {
  const ui = SpreadsheetApp.getUi();
  
  // --- PASO 1: EJECUTAR EL ARCHIVADO PRIMERO ---
  Logger.log("Ejecutando archivado de pendientes previo a la sincronización...");
  ui.alert('Paso 1 de 3: Archivando seguimientos pendientes en las planillas de seguimiento... Por favor, espera.');
  archivarPendientesDiarios(); // Llama a la función

  // --- PASO 2: EJECUTAR EL PRE-CHEQUEO ---
  Logger.log("Ejecutando pre-chequeo de sincronización...");
  ui.alert('Paso 2 de 3: Contando todos los cambios para sincronizar...');
  const cambiosPendientes = prepararSincronizacionDeRetorno();

  // --- PASO 3: CONFIRMAR Y SINCRONIZAR ---
  if (cambiosPendientes > 0) {
    const mensaje = `Se encontraron ${cambiosPendientes} registros con actualizaciones (incluyendo el historial recién archivado).\n\n¿Deseas sincronizar estos cambios ahora en el "Consolidado Indicaciones"?`;
    const respuesta = ui.alert('Paso 3 de 3: Confirmación de Sincronización', mensaje, ui.ButtonSet.YES_NO);

    if (respuesta == ui.Button.YES) {
      ui.alert('Iniciando sincronización final... Por favor, espera.');
      Paso4_SincronizarRetornoDeDatos();
      ui.alert('¡Proceso completado!', 'Todos los datos han sido archivados y sincronizados exitosamente.', ui.ButtonSet.OK);
    } else {
      ui.alert('Sincronización cancelada.', 'Se han archivado los seguimientos, pero no se han traído al consolidado.', ui.ButtonSet.OK);
    }
  } else if (cambiosPendientes === 0) {
    ui.alert('Todo está al día. No se encontraron cambios nuevos para sincronizar.');
  } else {
    ui.alert('Ocurrió un error al revisar los cambios. Contacte al administrador del sistema.');
  }
}*/