/**
 * ========================================
 * FUNCIÓN: DIVIDIR HOJA EN BLOQUES DE 5,000
 * ========================================
 * 
 * Divide una hoja con muchos registros en varias hojas
 * de máximo 5,000 registros cada una
 * 
 * EJECUTAR DESDE CONSOLA: dividirHojaEn5Mil()
 */

/**
 * Divide la hoja activa en múltiples hojas de 5,000 registros
 * Se ejecuta solo desde consola/editor de scripts
 */
function dividirHojaEn5Mil() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var hojaOriginal = ss.getActiveSheet();
    var nombreOriginal = hojaOriginal.getName();
    
    Logger.log('=== INICIANDO DIVISIÓN DE HOJA ===');
    Logger.log('Hoja a dividir: ' + nombreOriginal);
    
    // Obtener datos
    var ultimaFila = hojaOriginal.getLastRow();
    var ultimaColumna = hojaOriginal.getLastColumn();
    
    if (ultimaFila <= 1) {
      Logger.log('❌ La hoja solo tiene encabezados o está vacía');
      return;
    }
    
    Logger.log('Total de filas (incluyendo encabezado): ' + ultimaFila);
    Logger.log('Total de columnas: ' + ultimaColumna);
    
    // Obtener encabezados (fila 1)
    var encabezados = hojaOriginal.getRange(1, 1, 1, ultimaColumna).getValues()[0];
    Logger.log('Encabezados obtenidos: ' + encabezados.length + ' columnas');
    
    // Calcular cuántas hojas necesitamos
    var registrosTotales = ultimaFila - 1; // Sin contar encabezado
    var registrosPorHoja = 5000;
    var cantidadHojas = Math.ceil(registrosTotales / registrosPorHoja);
    
    Logger.log('');
    Logger.log('📊 RESUMEN:');
    Logger.log('- Registros totales (sin encabezado): ' + registrosTotales);
    Logger.log('- Registros por hoja: ' + registrosPorHoja);
    Logger.log('- Hojas a crear: ' + cantidadHojas);
    Logger.log('');
    
    // Crear las hojas y copiar los datos
    for (var i = 0; i < cantidadHojas; i++) {
      var filaInicio = (i * registrosPorHoja) + 2; // +2 porque fila 1 es encabezado
      var filasACopiar = Math.min(registrosPorHoja, ultimaFila - filaInicio + 1);
      
      if (filasACopiar <= 0) break;
      
      // Crear nombre de la nueva hoja
      var nombreNuevaHoja = nombreOriginal + 'PARTE' + (i + 1);
      
      Logger.log('📄 Creando hoja ' + (i + 1) + '/' + cantidadHojas + ': ' + nombreNuevaHoja);
      Logger.log('   Copiando filas ' + filaInicio + ' a ' + (filaInicio + filasACopiar - 1));
      
      // Crear nueva hoja
      var nuevaHoja = ss.insertSheet(nombreNuevaHoja);
      
      // Copiar encabezados
      nuevaHoja.getRange(1, 1, 1, ultimaColumna).setValues([encabezados]);
      
      // Aplicar formato a encabezados
      nuevaHoja.getRange(1, 1, 1, ultimaColumna)
        .setBackground('#4CAF50')
        .setFontColor('white')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
      
      // Congelar fila de encabezados
      nuevaHoja.setFrozenRows(1);
      
      // Copiar datos en bloques para evitar timeout
      var bloque = 1000; // Copiar de a 1000 filas
      var filasCopiadasEnHoja = 0;
      
      while (filasCopiadasEnHoja < filasACopiar) {
        var filasEnEsteBloque = Math.min(bloque, filasACopiar - filasCopiadasEnHoja);
        var filaOrigenActual = filaInicio + filasCopiadasEnHoja;
        var filaDestinoActual = 2 + filasCopiadasEnHoja;
        
        // Obtener datos del bloque
        var datosBloque = hojaOriginal.getRange(filaOrigenActual, 1, filasEnEsteBloque, ultimaColumna).getValues();
        
        // Pegar en nueva hoja
        nuevaHoja.getRange(filaDestinoActual, 1, filasEnEsteBloque, ultimaColumna).setValues(datosBloque);
        
        filasCopiadasEnHoja += filasEnEsteBloque;
        
        Logger.log('   → Copiadas ' + filasCopiadasEnHoja + '/' + filasACopiar + ' filas');
      }
      
      // Ajustar anchos de columna
      for (var col = 1; col <= ultimaColumna; col++) {
        var anchoOriginal = hojaOriginal.getColumnWidth(col);
        nuevaHoja.setColumnWidth(col, anchoOriginal);
      }
      
      Logger.log('   ✅ Hoja creada exitosamente con ' + filasACopiar + ' registros');
      Logger.log('');
    }
    
    Logger.log('');
    Logger.log('╔═══════════════════════════════════════════════════╗');
    Logger.log('║           ✅ DIVISIÓN COMPLETADA                 ║');
    Logger.log('╚═══════════════════════════════════════════════════╝');
    Logger.log('');
    Logger.log('📊 RESULTADO FINAL:');
    Logger.log('- Hoja original: ' + nombreOriginal + ' (' + registrosTotales + ' registros)');
    Logger.log('- Hojas creadas: ' + cantidadHojas);
    Logger.log('- Total procesado: ' + registrosTotales + ' registros');
    Logger.log('');
    Logger.log('💡 NOTA: La hoja original NO fue modificada');
    Logger.log('💡 Puedes eliminarla manualmente si lo deseas');
    
  } catch (error) {
    Logger.log('');
    Logger.log('❌ ERROR en dividirHojaEn5Mil:');
    Logger.log(error.toString());
    Logger.log('');
    Logger.log('Stack trace:');
    Logger.log(error.stack);
  }
}

/**
 * VERSIÓN PERSONALIZABLE: Permite elegir la cantidad de registros por hoja
 * 
 * @param {number} registrosPorHoja - Cantidad de registros por cada hoja nueva (default: 5000)
 */
function dividirHojaEnBloques(registrosPorHoja) {
  registrosPorHoja = registrosPorHoja || 5000;
  
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var hojaOriginal = ss.getActiveSheet();
    var nombreOriginal = hojaOriginal.getName();
    
    Logger.log('=== INICIANDO DIVISIÓN DE HOJA ===');
    Logger.log('Hoja a dividir: ' + nombreOriginal);
    Logger.log('Registros por hoja: ' + registrosPorHoja);
    
    // Obtener datos
    var ultimaFila = hojaOriginal.getLastRow();
    var ultimaColumna = hojaOriginal.getLastColumn();
    
    if (ultimaFila <= 1) {
      Logger.log('❌ La hoja solo tiene encabezados o está vacía');
      return;
    }
    
    Logger.log('Total de filas (incluyendo encabezado): ' + ultimaFila);
    Logger.log('Total de columnas: ' + ultimaColumna);
    
    // Obtener encabezados (fila 1)
    var encabezados = hojaOriginal.getRange(1, 1, 1, ultimaColumna).getValues()[0];
    
    // Calcular cuántas hojas necesitamos
    var registrosTotales = ultimaFila - 1;
    var cantidadHojas = Math.ceil(registrosTotales / registrosPorHoja);
    
    Logger.log('');
    Logger.log('📊 RESUMEN:');
    Logger.log('- Registros totales: ' + registrosTotales);
    Logger.log('- Hojas a crear: ' + cantidadHojas);
    Logger.log('');
    
    // Crear las hojas
    for (var i = 0; i < cantidadHojas; i++) {
      var filaInicio = (i * registrosPorHoja) + 2;
      var filasACopiar = Math.min(registrosPorHoja, ultimaFila - filaInicio + 1);
      
      if (filasACopiar <= 0) break;
      
      var nombreNuevaHoja = nombreOriginal + 'PARTE' + (i + 1);
      
      Logger.log('📄 Procesando hoja ' + (i + 1) + '/' + cantidadHojas + ': ' + nombreNuevaHoja);
      
      var nuevaHoja = ss.insertSheet(nombreNuevaHoja);
      
      // Copiar encabezados
      nuevaHoja.getRange(1, 1, 1, ultimaColumna).setValues([encabezados]);
      nuevaHoja.getRange(1, 1, 1, ultimaColumna)
        .setBackground('#4CAF50')
        .setFontColor('white')
        .setFontWeight('bold');
      nuevaHoja.setFrozenRows(1);
      
      // Copiar datos en bloques
      var bloque = 1000;
      var filasCopiadasEnHoja = 0;
      
      while (filasCopiadasEnHoja < filasACopiar) {
        var filasEnEsteBloque = Math.min(bloque, filasACopiar - filasCopiadasEnHoja);
        var filaOrigenActual = filaInicio + filasCopiadasEnHoja;
        var filaDestinoActual = 2 + filasCopiadasEnHoja;
        
        var datosBloque = hojaOriginal.getRange(filaOrigenActual, 1, filasEnEsteBloque, ultimaColumna).getValues();
        nuevaHoja.getRange(filaDestinoActual, 1, filasEnEsteBloque, ultimaColumna).setValues(datosBloque);
        
        filasCopiadasEnHoja += filasEnEsteBloque;
      }
      
      Logger.log('   ✅ Completada con ' + filasACopiar + ' registros');
    }
    
    Logger.log('');
    Logger.log('✅ DIVISIÓN COMPLETADA - ' + cantidadHojas + ' hojas creadas');
    
  } catch (error) {
    Logger.log('❌ ERROR: ' + error.toString());
  }
}