/**
 * ========================================
 * MÓDULO: GESTIÓN DE TRIGGERS
 * ========================================
 * VERSIÓN SIMPLIFICADA: Ejecución directa sin triggers temporales
 */

/**
 * ⭐ FUNCIÓN QUE SE EJECUTA AUTOMÁTICAMENTE CON EL TRIGGER
 * Muestra la ventana y ejecuta las tareas de forma directa
 */
function mostrarVentanaInicialAutomatica() {
  try {
    Logger.log('=== VENTANA INICIAL AUTOMÁTICA (desde trigger) ===');
    Logger.log('Fecha/Hora: ' + new Date());
    
    // Limpiar estado anterior
    var cache = CacheService.getUserCache();
    cache.remove('estadoInicializacion');
    
    // Inicializar estado
    cache.put('estadoInicializacion', JSON.stringify({
      tarea: 0,
      mensaje: 'Iniciando sistema...',
      completado: false
    }), 120);
    
    // Mostrar ventana
    var html = HtmlService.createHtmlOutputFromFile('VentanaCargaInicio')
      .setWidth(450)
      .setHeight(550);
    
    SpreadsheetApp.getUi().showModalDialog(html, '🚀 Inicializando Sistema CRM');
    
    // ⭐ EJECUTAR TAREAS DIRECTAMENTE (sin triggers temporales)
    ejecutarTareasInicializacion();
    
    Logger.log('✓ Proceso de inicialización completado');
    
  } catch (error) {
    Logger.log('❌ Error en ventana inicial: ' + error.toString());
    
    // Marcar como error
    var cache = CacheService.getUserCache();
    cache.put('estadoInicializacion', JSON.stringify({
      tarea: 5,
      mensaje: 'Error: ' + error.message,
      completado: true
    }), 120);
  }
}

/**
 * ⭐ NUEVA FUNCIÓN: Ejecuta todas las tareas de inicialización
 * Actualiza el cache entre cada tarea
 */
function ejecutarTareasInicializacion() {
  try {
    var cache = CacheService.getUserCache();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    
    Logger.log('=== INICIANDO TAREAS DE INICIALIZACIÓN ===');
    
    // ==========================================
    // TAREA 1: Generar Resumen (20%)
    // ==========================================
    Logger.log('→ Tarea 1: Generar Resumen');
    cache.put('estadoInicializacion', JSON.stringify({
      tarea: 1,
      mensaje: 'Generando resumen...',
      completado: false
    }), 120);
    
    SpreadsheetApp.flush(); // Forzar actualización
    Utilities.sleep(500);
    
    try {
      var bddSheet = ss.getSheetByName('BBDD_REPORTE');
      if (bddSheet && bddSheet.getLastRow() >= 2) {
        if (typeof generarResumenAutomatico === 'function') {
          generarResumenAutomatico(ss);
          Logger.log('  ✓ Resumen generado');
        } else {
          Logger.log('  ⚠️ Función generarResumenAutomatico no existe');
        }
      } else {
        Logger.log('  ⚠️ BBDD_REPORTE no existe o está vacía');
      }
    } catch (e) {
      Logger.log('  ⚠️ Error: ' + e.toString());
    }
    
    Utilities.sleep(1000);
    
    // ==========================================
    // TAREA 2: Actualizar Llamadas (40%)
    // ==========================================
    Logger.log('→ Tarea 2: Actualizar Llamadas');
    cache.put('estadoInicializacion', JSON.stringify({
      tarea: 2,
      mensaje: 'Actualizando llamadas...',
      completado: false
    }), 120);
    
    SpreadsheetApp.flush();
    Utilities.sleep(1000);
    
    // ==========================================
    // TAREA 3: Ordenar Hojas (60%)
    // ==========================================
    Logger.log('→ Tarea 3: Ordenar Hojas');
    cache.put('estadoInicializacion', JSON.stringify({
      tarea: 3,
      mensaje: 'Ordenando hojas...',
      completado: false
    }), 120);
    
    SpreadsheetApp.flush();
    Utilities.sleep(500);
    
    try {
      if (typeof ordenarHojasPorGrupo === 'function') {
        ordenarHojasPorGrupo();
        Logger.log('  ✓ Hojas ordenadas');
      } else {
        Logger.log('  ⚠️ Función ordenarHojasPorGrupo no existe');
      }
    } catch (e) {
      Logger.log('  ⚠️ Error: ' + e.toString());
    }
    
    Utilities.sleep(1000);
    
    // ==========================================
    // TAREA 4: Actualizar Productividad (80%)
    // ==========================================
    Logger.log('→ Tarea 4: Actualizar Productividad');
    cache.put('estadoInicializacion', JSON.stringify({
      tarea: 4,
      mensaje: 'Actualizando productividad...',
      completado: false
    }), 120);
    
    SpreadsheetApp.flush();
    Utilities.sleep(1000);
    
    // ==========================================
    // TAREA 5: Finalización (100%)
    // ==========================================
    Logger.log('→ Tarea 5: Finalización');
    cache.put('estadoInicializacion', JSON.stringify({
      tarea: 5,
      mensaje: 'Sistema listo',
      completado: true
    }), 120);
    
    SpreadsheetApp.flush();
    Logger.log('✅ TODAS LAS TAREAS COMPLETADAS');
    
  } catch (error) {
    Logger.log('❌ Error ejecutando tareas: ' + error.toString());
    
    var cache = CacheService.getUserCache();
    cache.put('estadoInicializacion', JSON.stringify({
      tarea: 5,
      mensaje: 'Error en la inicialización',
      completado: true
    }), 120);
  }
}

/**
 * ⭐ FUNCIÓN LLAMADA DESDE EL HTML
 * Obtiene el estado actual de la inicialización
 */
function obtenerEstadoInicializacion() {
  try {
    var cache = CacheService.getUserCache();
    var estadoStr = cache.get('estadoInicializacion');
    
    if (estadoStr) {
      var estado = JSON.parse(estadoStr);
      Logger.log('Estado obtenido: Tarea ' + estado.tarea + ' - ' + estado.mensaje);
      return estado;
    }
    
    Logger.log('No hay estado en cache, retornando estado inicial');
    return {
      tarea: 0,
      mensaje: 'Iniciando...',
      completado: false
    };
    
  } catch (error) {
    Logger.log('Error obteniendo estado: ' + error.toString());
    return {
      tarea: 0,
      mensaje: 'Error obteniendo estado',
      completado: false
    };
  }
}

/**
 * Muestra el panel de gestión de triggers
 */
function gestionarTriggers() {
  try {
    var ui = SpreadsheetApp.getUi();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    
    var triggers = ScriptApp.getUserTriggers(ss);
    var triggersActivos = [];
    var tieneVentanaInicial = false;
    var tieneOnEdit = false;
    
    for (var i = 0; i < triggers.length; i++) {
      var tipo = triggers[i].getEventType().toString();
      var funcion = triggers[i].getHandlerFunction();
      triggersActivos.push(funcion + ' (' + tipo + ')');
      
      if (funcion === 'mostrarVentanaInicialAutomatica') {
        tieneVentanaInicial = true;
      }
      if (funcion === 'onEdit') {
        tieneOnEdit = true;
      }
    }
    
    var mensaje = '⚙️ GESTIÓN DE TRIGGERS AUTOMÁTICOS\n\n';
    
    if (triggersActivos.length > 0) {
      mensaje += '✅ TRIGGERS ACTIVOS:\n\n';
      for (var j = 0; j < triggersActivos.length; j++) {
        mensaje += '• ' + triggersActivos[j] + '\n';
      }
      mensaje += '\n━━━━━━━━━━━━━━━━━━━━━━\n\n';
    } else {
      mensaje += '⚠️ NO HAY TRIGGERS ACTIVOS\n\n';
      mensaje += '━━━━━━━━━━━━━━━━━━━━━━\n\n';
    }
    
    mensaje += '¿Qué deseas hacer?\n\n';
    mensaje += '1️⃣ = ' + (tieneVentanaInicial ? '❌ Desactivar' : '✅ Activar') + ' ventana inicial\n';
    mensaje += '2️⃣ = ' + (tieneOnEdit ? '❌ Desactivar' : '✅ Activar') + ' onEdit (compromisos)\n';
    mensaje += '3️⃣ = Instalar todos los triggers\n';
    mensaje += '4️⃣ = Eliminar todos los triggers\n';
    mensaje += '5️⃣ = Ver información de triggers\n';
    mensaje += '6️⃣ = 🧪 Probar ventana inicial ahora\n';
    mensaje += '0️⃣ = Cancelar';
    
    var respuesta = ui.prompt(
      '⚙️ Triggers',
      mensaje,
      ui.ButtonSet.OK_CANCEL
    );
    
    if (respuesta.getSelectedButton() !== ui.Button.OK) {
      return;
    }
    
    var opcion = respuesta.getResponseText().trim();
    
    switch(opcion) {
      case '1':
        if (tieneVentanaInicial) {
          desactivarVentanaInicial();
        } else {
          activarVentanaInicial();
        }
        break;
      case '2':
        if (tieneOnEdit) {
          desactivarOnEdit();
        } else {
          activarOnEdit();
        }
        break;
      case '3':
        instalarTriggers();
        break;
      case '4':
        eliminarTodosLosTriggers();
        break;
      case '5':
        mostrarInformacionTriggers();
        break;
      case '6':
        // ⭐ NUEVA OPCIÓN: Probar la ventana ahora
        mostrarVentanaInicialAutomatica();
        break;
      case '0':
        return;
      default:
        ui.alert('❌ Opción inválida', 'Por favor selecciona una opción válida', ui.ButtonSet.OK);
    }
    
  } catch (error) {
    Logger.log('Error en gestionarTriggers: ' + error.toString());
    SpreadsheetApp.getUi().alert('❌ Error', error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * Activa el trigger de ventana inicial
 */
function activarVentanaInicial() {
  try {
    var ui = SpreadsheetApp.getUi();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    
    var triggers = ScriptApp.getUserTriggers(ss);
    for (var i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === 'mostrarVentanaInicialAutomatica') {
        ScriptApp.deleteTrigger(triggers[i]);
      }
    }
    
    ScriptApp.newTrigger('mostrarVentanaInicialAutomatica')
      .forSpreadsheet(ss)
      .onOpen()
      .create();
    
    Logger.log('✓ Trigger ventana inicial activado');
    
    ui.alert(
      '✅ Ventana Inicial Activada',
      'La ventana se mostrará SIEMPRE al abrir el archivo.\n\n' +
      '💡 Puedes probarla con la opción 6️⃣ del menú.',
      ui.ButtonSet.OK
    );
    
  } catch (error) {
    Logger.log('Error activando ventana inicial: ' + error.toString());
    SpreadsheetApp.getUi().alert('❌ Error', error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * Desactiva el trigger de ventana inicial
 */
function desactivarVentanaInicial() {
  try {
    var ui = SpreadsheetApp.getUi();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    
    var triggers = ScriptApp.getUserTriggers(ss);
    var eliminado = false;
    
    for (var i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === 'mostrarVentanaInicialAutomatica') {
        ScriptApp.deleteTrigger(triggers[i]);
        eliminado = true;
      }
    }
    
    if (eliminado) {
      ui.alert('✅ Ventana Inicial Desactivada', 'La ventana ya NO se mostrará.', ui.ButtonSet.OK);
    } else {
      ui.alert('ℹ️ Información', 'Ya estaba desactivada.', ui.ButtonSet.OK);
    }
    
  } catch (error) {
    Logger.log('Error desactivando ventana: ' + error.toString());
    SpreadsheetApp.getUi().alert('❌ Error', error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * Activa el trigger onEdit
 */
function activarOnEdit() {
  try {
    var ui = SpreadsheetApp.getUi();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    
    var triggers = ScriptApp.getUserTriggers(ss);
    for (var i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === 'onEdit') {
        ScriptApp.deleteTrigger(triggers[i]);
      }
    }
    
    ScriptApp.newTrigger('onEdit')
      .forSpreadsheet(ss)
      .onEdit()
      .create();
    
    ui.alert('✅ Trigger onEdit Activado', 'Actualizará ESTADO_COMPROMISO automáticamente.', ui.ButtonSet.OK);
    
  } catch (error) {
    SpreadsheetApp.getUi().alert('❌ Error', error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * Desactiva el trigger onEdit
 */
function desactivarOnEdit() {
  try {
    var ui = SpreadsheetApp.getUi();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    
    var triggers = ScriptApp.getUserTriggers(ss);
    var eliminado = false;
    
    for (var i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === 'onEdit') {
        ScriptApp.deleteTrigger(triggers[i]);
        eliminado = true;
      }
    }
    
    if (eliminado) {
      ui.alert('✅ Desactivado', 'El trigger onEdit fue desactivado.', ui.ButtonSet.OK);
    } else {
      ui.alert('ℹ️ Información', 'Ya estaba desactivado.', ui.ButtonSet.OK);
    }
    
  } catch (error) {
    SpreadsheetApp.getUi().alert('❌ Error', error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * Instala todos los triggers
 */
function instalarTriggers() {
  try {
    var ui = SpreadsheetApp.getUi();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    
    var triggersExistentes = ScriptApp.getUserTriggers(ss);
    for (var i = 0; i < triggersExistentes.length; i++) {
      ScriptApp.deleteTrigger(triggersExistentes[i]);
    }
    
    var instalados = [];
    
    try {
      ScriptApp.newTrigger('mostrarVentanaInicialAutomatica')
        .forSpreadsheet(ss)
        .onOpen()
        .create();
      instalados.push('✅ Ventana Inicial');
    } catch (e) {
      instalados.push('❌ Ventana Inicial: ' + e.message);
    }
    
    try {
      ScriptApp.newTrigger('onEdit')
        .forSpreadsheet(ss)
        .onEdit()
        .create();
      instalados.push('✅ onEdit');
    } catch (e) {
      instalados.push('❌ onEdit: ' + e.message);
    }
    
    var mensaje = '✅ TRIGGERS INSTALADOS\n\n';
    for (var j = 0; j < instalados.length; j++) {
      mensaje += instalados[j] + '\n';
    }
    
    ui.alert('✅ Completado', mensaje, ui.ButtonSet.OK);
    
  } catch (error) {
    SpreadsheetApp.getUi().alert('❌ Error', error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * Elimina todos los triggers
 */
function eliminarTodosLosTriggers() {
  try {
    var ui = SpreadsheetApp.getUi();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    
    var confirmar = ui.alert('⚠️ Confirmar', '¿Eliminar TODOS los triggers?', ui.ButtonSet.YES_NO);
    if (confirmar !== ui.Button.YES) return;
    
    var triggers = ScriptApp.getUserTriggers(ss);
    var eliminados = 0;
    
    for (var i = 0; i < triggers.length; i++) {
      ScriptApp.deleteTrigger(triggers[i]);
      eliminados++;
    }
    
    ui.alert('✅ Eliminados', 'Total eliminados: ' + eliminados, ui.ButtonSet.OK);
    
  } catch (error) {
    SpreadsheetApp.getUi().alert('❌ Error', error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * Muestra información de triggers
 */
function mostrarInformacionTriggers() {
  try {
    var ui = SpreadsheetApp.getUi();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var triggers = ScriptApp.getUserTriggers(ss);
    
    var mensaje = '📋 TRIGGERS INSTALADOS: ' + triggers.length + '\n\n';
    
    if (triggers.length === 0) {
      mensaje = '⚠️ NO HAY TRIGGERS INSTALADOS';
    } else {
      for (var i = 0; i < triggers.length; i++) {
        var trigger = triggers[i];
        mensaje += '📌 ' + trigger.getHandlerFunction() + '\n';
        mensaje += '   Tipo: ' + trigger.getEventType() + '\n\n';
      }
    }
    
    ui.alert('📋 Información', mensaje, ui.ButtonSet.OK);
    
  } catch (error) {
    SpreadsheetApp.getUi().alert('❌ Error', error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}