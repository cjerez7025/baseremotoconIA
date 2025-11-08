/**
 * ========================================
 * MÓDULO: LINKS A NOTEBOOKS DE SEGUROS
 * ========================================
 * 
 * Gestiona los links de NotebookLM según el sponsor del ejecutivo
 * Detecta automáticamente el sponsor del usuario y abre el link correspondiente
 */

/**
 * Nombre de la hoja de configuración de links
 */
const NOMBRE_HOJA_LINKS = 'CONFIG_LINKS_SEGUROS';

/**
 * ✅ FUNCIÓN PRINCIPAL: Abrir NotebookLM del seguro según sponsor
 * Esta función es llamada desde el menú
 */
function abrirNotebookSeguro() {
  try {
    Logger.log('=== ABRIENDO NOTEBOOK DE SEGURO ===');
    
    // 1. Obtener el sponsor del usuario actual
    var sponsor = obtenerSponsorUsuario();
    
    if (!sponsor) {
      mostrarDialogoError('No se pudo detectar tu sponsor', 
        'No se encontró información de sponsor en tus datos.\n\n' +
        'Por favor contacta a tu supervisor.');
      return;
    }
    
    Logger.log('Sponsor detectado: ' + sponsor);
    
    // 2. Buscar el link del notebook correspondiente
    var infoLink = obtenerLinkPorSponsor(sponsor);
    
    if (!infoLink) {
      mostrarDialogoError('No disponible para tu sponsor', 
        'No hay un NotebookLM configurado para el sponsor: ' + sponsor + '\n\n' +
        'Contacta a tu supervisor para más información.');
      return;
    }
    
    // 3. Verificar que el link esté activo
    if (!infoLink.activo) {
      mostrarDialogoError('Link deshabilitado', 
        'El link del seguro de ' + sponsor + ' está temporalmente deshabilitado.\n\n' +
        'Contacta a tu supervisor.');
      return;
    }
    
    // 4. Mostrar diálogo elegante con la información
    mostrarDialogoNotebook(sponsor, infoLink);
    
    Logger.log('✓ Diálogo de notebook mostrado exitosamente');
    
  } catch (error) {
    Logger.log('❌ Error en abrirNotebookSeguro: ' + error.toString());
    SpreadsheetApp.getUi().alert(
      '❌ Error',
      'Error al abrir el notebook:\n\n' + error.message,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  }
}

/**
 * ✅ Obtiene el sponsor del usuario actual desde BBDD_REPORTE
 * Busca el sponsor en la primera fila de datos del ejecutivo
 */
function obtenerSponsorUsuario() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var bddSheet = ss.getSheetByName('BBDD_REPORTE');
    
    if (!bddSheet) {
      Logger.log('⚠️ BBDD_REPORTE no existe');
      return null;
    }
    
    // Obtener email y hoja del usuario
    var email = obtenerEmailConCache();
    if (!email) {
      Logger.log('⚠️ No se pudo obtener email del usuario');
      return null;
    }
    
    var hojaAsignada = obtenerHojaAsignada(email);
    Logger.log('Usuario: ' + email + ' | Hoja: ' + hojaAsignada);
    
    // Obtener todos los datos de BBDD_REPORTE
    var datos = bddSheet.getDataRange().getValues();
    if (datos.length < 2) {
      Logger.log('⚠️ BBDD_REPORTE sin datos');
      return null;
    }
    
    var headers = datos[0];
    
    // Buscar índices de columnas
    var sponsorIndex = -1;
    var ejecutivoIndex = -1;
    
    for (var i = 0; i < headers.length; i++) {
      var header = headers[i].toString().toUpperCase().trim();
      if (header === 'SPONSOR' || header === 'SPONSORS') {
        sponsorIndex = i;
      }
      if (header === 'EJECUTIVO' || header === 'NOMBRE_EJECUTIVO') {
        ejecutivoIndex = i;
      }
    }
    
    Logger.log('Índice SPONSOR: ' + sponsorIndex + ' | Índice EJECUTIVO: ' + ejecutivoIndex);
    
    if (sponsorIndex === -1) {
      Logger.log('⚠️ Columna SPONSOR no encontrada en BBDD_REPORTE');
      return null;
    }
    
    // Si es supervisor, buscar el primer sponsor disponible
    var rol = obtenerRolUsuario(email);
    if (rol === 'SUPERVISOR') {
      Logger.log('Usuario es SUPERVISOR, buscando primer sponsor disponible');
      for (var j = 1; j < datos.length; j++) {
        var sponsor = datos[j][sponsorIndex];
        if (sponsor && sponsor.toString().trim() !== '') {
          Logger.log('✓ Sponsor encontrado para supervisor: ' + sponsor);
          return sponsor.toString().trim();
        }
      }
    }
    
    // Si es ejecutivo, buscar sus registros
    if (ejecutivoIndex !== -1 && hojaAsignada) {
      // Normalizar nombre de hoja para comparación
      var nombreEjecutivo = hojaAsignada.replace(/_/g, ' ').toLowerCase();
      
      for (var k = 1; k < datos.length; k++) {
        var ejecutivo = datos[k][ejecutivoIndex];
        if (ejecutivo) {
          var nombreFila = ejecutivo.toString().toLowerCase().trim();
          if (nombreFila.indexOf(nombreEjecutivo) !== -1 || nombreEjecutivo.indexOf(nombreFila) !== -1) {
            var sponsor = datos[k][sponsorIndex];
            if (sponsor && sponsor.toString().trim() !== '') {
              Logger.log('✓ Sponsor encontrado: ' + sponsor);
              return sponsor.toString().trim();
            }
          }
        }
      }
    }
    
    // Si no encontró por ejecutivo, buscar el primer sponsor disponible
    Logger.log('⚠️ No se encontró sponsor específico, buscando primer disponible');
    for (var m = 1; m < datos.length; m++) {
      var sponsorGeneral = datos[m][sponsorIndex];
      if (sponsorGeneral && sponsorGeneral.toString().trim() !== '') {
        Logger.log('✓ Primer sponsor disponible: ' + sponsorGeneral);
        return sponsorGeneral.toString().trim();
      }
    }
    
    Logger.log('⚠️ No se encontró ningún sponsor');
    return null;
    
  } catch (error) {
    Logger.log('❌ Error obteniendo sponsor: ' + error.toString());
    return null;
  }
}

/**
 * ✅ Obtiene la información del link según el sponsor
 * Busca en CONFIG_LINKS_SEGUROS
 */
function obtenerLinkPorSponsor(sponsor) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var configSheet = ss.getSheetByName(NOMBRE_HOJA_LINKS);
    
    if (!configSheet) {
      Logger.log('⚠️ CONFIG_LINKS_SEGUROS no existe');
      return null;
    }
    
    var ultimaFila = configSheet.getLastRow();
    if (ultimaFila < 2) {
      Logger.log('⚠️ CONFIG_LINKS_SEGUROS sin datos');
      return null;
    }
    
    // Obtener datos (omitir encabezado)
    var datos = configSheet.getRange(2, 1, ultimaFila - 1, 4).getValues();
    
    // Normalizar sponsor para comparación
    var sponsorNormalizado = sponsor.toString().trim().toLowerCase();
    
    // Buscar coincidencia
    for (var i = 0; i < datos.length; i++) {
      var sponsorFila = datos[i][0]; // Columna A: Sponsor
      
      if (sponsorFila) {
        var sponsorFilaNormalizado = sponsorFila.toString().trim().toLowerCase();
        
        if (sponsorFilaNormalizado === sponsorNormalizado) {
          return {
            sponsor: datos[i][0],
            nombre: datos[i][1],
            url: datos[i][2],
            activo: datos[i][3] === true || datos[i][3] === 'TRUE' || datos[i][3] === 'VERDADERO'
          };
        }
      }
    }
    
    Logger.log('⚠️ No se encontró link para sponsor: ' + sponsor);
    return null;
    
  } catch (error) {
    Logger.log('❌ Error obteniendo link: ' + error.toString());
    return null;
  }
}

/**
 * ✅ Muestra el diálogo elegante con el link del notebook
 */
function mostrarDialogoNotebook(sponsor, infoLink) {
  try {
    var html = HtmlService.createTemplateFromFile('DialogoNotebook');
    
    // Pasar datos al template
    html.sponsor = sponsor;
    html.nombreSeguro = infoLink.nombre;
    html.url = infoLink.url;
    
    var htmlOutput = html.evaluate()
      .setWidth(500)
      .setHeight(600);
    
    SpreadsheetApp.getUi().showModalDialog(htmlOutput, '📚 Consultar Seguro - ' + sponsor);
    
  } catch (error) {
    Logger.log('❌ Error mostrando diálogo: ' + error.toString());
    throw error;
  }
}

/**
 * ✅ Muestra un diálogo de error simple
 */
function mostrarDialogoError(titulo, mensaje) {
  SpreadsheetApp.getUi().alert(
    '⚠️ ' + titulo,
    mensaje,
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * ✅ Crea la hoja CONFIG_LINKS_SEGUROS si no existe
 * Llamar manualmente desde el editor de scripts o crear un menú
 */
function crearHojaConfigLinksSeguros() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var configSheet = ss.getSheetByName(NOMBRE_HOJA_LINKS);
    
    // Si ya existe, preguntar si sobrescribir
    if (configSheet) {
      var ui = SpreadsheetApp.getUi();
      var respuesta = ui.alert(
        '⚠️ Hoja ya existe',
        'CONFIG_LINKS_SEGUROS ya existe.\n\n¿Deseas recrearla? Se perderán los datos actuales.',
        ui.ButtonSet.YES_NO
      );
      
      if (respuesta !== ui.Button.YES) {
        return;
      }
      
      ss.deleteSheet(configSheet);
    }
    
    // Crear hoja
    configSheet = ss.insertSheet(NOMBRE_HOJA_LINKS);
    
    // Crear encabezados
    var encabezados = ['Sponsor', 'Nombre_Seguro', 'URL_NotebookLM', 'Activo'];
    configSheet.getRange(1, 1, 1, encabezados.length).setValues([encabezados]);
    
    // Formatear encabezados
    configSheet.getRange(1, 1, 1, encabezados.length)
      .setBackground('#673AB7')
      .setFontColor('white')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');
    
    // Agregar datos de ejemplo
    var datosEjemplo = [
      ['ACHS', 'Seguro ACHS', 'https://notebooklm.google.com/notebook/426dbe30-5b50-466f-a276-f09c86f56245', true],
      ['Interclinica', 'Seguro Interclinica', 'https://notebooklm.google.com/notebook/1f3d32b5-caea-4e5f-a081-677587de8214', true]
    ];
    
    configSheet.getRange(2, 1, datosEjemplo.length, 4).setValues(datosEjemplo);
    
    // Formatear columnas
    configSheet.setColumnWidth(1, 150); // Sponsor
    configSheet.setColumnWidth(2, 200); // Nombre_Seguro
    configSheet.setColumnWidth(3, 500); // URL_NotebookLM
    configSheet.setColumnWidth(4, 80);  // Activo
    
    // Centrar columna Activo
    configSheet.getRange(2, 4, 100, 1).setHorizontalAlignment('center');
    
    // Congelar primera fila
    configSheet.setFrozenRows(1);
    
    Logger.log('✓ CONFIG_LINKS_SEGUROS creada exitosamente');
    
    SpreadsheetApp.getUi().alert(
      '✅ Hoja Creada',
      'CONFIG_LINKS_SEGUROS creada con éxito.\n\n' +
      '📊 Contiene 2 ejemplos:\n' +
      '• ACHS\n' +
      '• Interclinica\n\n' +
      'Puedes agregar más sponsors según necesites.',
      SpreadsheetApp.getUi().ButtonSet.OK
    );
    
    // Mostrar la hoja
    ss.setActiveSheet(configSheet);
    
  } catch (error) {
    Logger.log('❌ Error creando CONFIG_LINKS_SEGUROS: ' + error.toString());
    SpreadsheetApp.getUi().alert(
      '❌ Error',
      'Error al crear CONFIG_LINKS_SEGUROS:\n\n' + error.message,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  }
}

/**
 * ✅ Función de diagnóstico para verificar la configuración
 */
function diagnosticarSistemaSeguros() {
  try {
    Logger.log('=== DIAGNÓSTICO: SISTEMA DE SEGUROS ===');
    Logger.log('');
    
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // 1. Verificar CONFIG_LINKS_SEGUROS
    Logger.log('1. VERIFICANDO CONFIG_LINKS_SEGUROS...');
    var configSheet = ss.getSheetByName(NOMBRE_HOJA_LINKS);
    
    if (!configSheet) {
      Logger.log('   ❌ CONFIG_LINKS_SEGUROS NO EXISTE');
      Logger.log('   → Ejecuta: crearHojaConfigLinksSeguros()');
    } else {
      Logger.log('   ✓ CONFIG_LINKS_SEGUROS existe');
      var ultimaFila = configSheet.getLastRow();
      Logger.log('   → Registros: ' + (ultimaFila - 1));
      
      if (ultimaFila > 1) {
        var datos = configSheet.getRange(2, 1, ultimaFila - 1, 4).getValues();
        for (var i = 0; i < datos.length; i++) {
          var activo = datos[i][3] === true ? '✓' : '✗';
          Logger.log('   ' + (i + 1) + '. ' + datos[i][0] + ' (' + activo + ')');
        }
      }
    }
    Logger.log('');
    
    // 2. Verificar BBDD_REPORTE
    Logger.log('2. VERIFICANDO BBDD_REPORTE...');
    var bddSheet = ss.getSheetByName('BBDD_REPORTE');
    
    if (!bddSheet) {
      Logger.log('   ❌ BBDD_REPORTE NO EXISTE');
    } else {
      Logger.log('   ✓ BBDD_REPORTE existe');
      var datos = bddSheet.getDataRange().getValues();
      if (datos.length > 0) {
        var headers = datos[0];
        var tieneSponsor = false;  // ✅ CORREGIDO - ERA "tieneColumna sponsor"
        var sponsorIndex = -1;
        
        for (var j = 0; j < headers.length; j++) {
          if (headers[j].toString().toUpperCase() === 'SPONSOR') {
            tieneSponsor = true;
            sponsorIndex = j;
            break;
          }
        }
        
        if (tieneSponsor) {
          Logger.log('   ✓ Columna SPONSOR encontrada en posición: ' + (sponsorIndex + 1));
          
          // Analizar sponsors únicos
          var sponsorsSet = {};
          for (var k = 1; k < datos.length; k++) {
            var sponsor = datos[k][sponsorIndex];
            if (sponsor && sponsor.toString().trim() !== '') {
              var sponsorStr = sponsor.toString().trim();
              if (!sponsorsSet[sponsorStr]) {
                sponsorsSet[sponsorStr] = 0;
              }
              sponsorsSet[sponsorStr]++;
            }
          }
          
          var sponsors = Object.keys(sponsorsSet).sort();
          Logger.log('   → Sponsors únicos: ' + sponsors.length);
          for (var m = 0; m < sponsors.length; m++) {
            Logger.log('      • ' + sponsors[m] + ' (' + sponsorsSet[sponsors[m]] + ' registros)');
          }
        } else {
          Logger.log('   ❌ Columna SPONSOR NO ENCONTRADA');
          Logger.log('   → Verifica que BBDD_REPORTE tenga una columna llamada "SPONSOR"');
        }
      }
    }
    Logger.log('');
    
    // 3. Probar detección de sponsor del usuario actual
    Logger.log('3. PROBANDO DETECCIÓN DE SPONSOR DEL USUARIO...');
    var sponsor = obtenerSponsorUsuario();
    if (sponsor) {
      Logger.log('   ✓ Sponsor detectado: ' + sponsor);
      
      // Buscar link
      var infoLink = obtenerLinkPorSponsor(sponsor);
      if (infoLink) {
        Logger.log('   ✓ Link encontrado para ' + sponsor);
        Logger.log('      → Nombre: ' + infoLink.nombre);
        Logger.log('      → URL: ' + infoLink.url.substring(0, 50) + '...');
        Logger.log('      → Activo: ' + (infoLink.activo ? 'SÍ' : 'NO'));
      } else {
        Logger.log('   ❌ No hay link configurado para: ' + sponsor);
        Logger.log('   → Agrégalo en CONFIG_LINKS_SEGUROS');
      }
    } else {
      Logger.log('   ❌ No se pudo detectar sponsor');
      Logger.log('   → Verifica que tengas datos en BBDD_REPORTE');
    }
    Logger.log('');
    
    Logger.log('=== FIN DEL DIAGNÓSTICO ===');
    
    SpreadsheetApp.getUi().alert(
      '🔬 Diagnóstico Completado',
      'El diagnóstico se ejecutó correctamente.\n\n' +
      'Revisa el LOG (Ver → Registros) para ver los resultados detallados.',
      SpreadsheetApp.getUi().ButtonSet.OK
    );
    
  } catch (error) {
    Logger.log('❌ Error en diagnóstico: ' + error.toString());
    SpreadsheetApp.getUi().alert(
      '❌ Error',
      'Error ejecutando diagnóstico:\n\n' + error.message,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  }
}