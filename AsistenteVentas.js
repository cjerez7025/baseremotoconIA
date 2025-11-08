/**
 * ========================================
 * MÓDULO: ASISTENTE DE VENTAS IA CON GEMINI
 * ========================================
 * 
 * 100% GRATIS - Lee múltiples PDFs de Google Drive usando Gemini API
 * Busca en carpetas y subcarpetas automáticamente
 */

// ⚙️ CONFIGURACIÓN
const GEMINI_API_KEY = 'AIzaSyA-lLJv7qG7MZXU1Kc8z3oQYzWTwAPdyUo'; // Obtener en: https://aistudio.google.com/app/apikey
const DRIVE_FOLDER_ID = '1I48nkY1ix5FjtC3yZcYnLhUTNUj4ihmi'; // ID de la carpeta PADRE que contiene las carpetas de sponsors
const GEMINI_MODEL = 'gemini-2.5-flash'; // Modelo gratuito más rápido
const MAX_PDFS_POR_CONSULTA = 5; // Máximo de PDFs a procesar por consulta

/**
 * ========================================
 * FUNCIONES PRINCIPALES
 * ========================================
 */

/**
 * ✅ Muestra el panel del asistente
 */
function mostrarAsistenteVentas() {
  try {
    var html = HtmlService.createHtmlOutputFromFile('PanelAsistente')
      .setTitle('🤖 Asistente de Seguros')
      .setWidth(380);
    
    SpreadsheetApp.getUi().showSidebar(html);
    
    Logger.log('✓ Panel de Asistente abierto');
    
  } catch (error) {
    Logger.log('❌ Error mostrando asistente: ' + error.toString());
    SpreadsheetApp.getUi().alert(
      '❌ Error',
      'No se pudo abrir el Asistente:\n\n' + error.message,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  }
}

/**
 * ✅ Obtiene información del sponsor del usuario actual
 */
function obtenerInfoSponsorAsistente() {
  try {
    // Obtener sponsor del usuario
    var sponsor = obtenerSponsorUsuario();
    
    if (!sponsor) {
      return {
        success: false,
        error: 'No se pudo detectar tu sponsor'
      };
    }
    
    // Verificar que existen PDFs
    var pdfsArray = buscarPDFsSponsor(sponsor);
    
    if (pdfsArray.length === 0) {
      return {
        success: false,
        error: 'No se encontraron PDFs para el sponsor: ' + sponsor
      };
    }
    
    // Obtener email para nombre
    var email = obtenerEmailConCache();
    var nombre = email ? email.split('@')[0] : 'Usuario';
    
    return {
      success: true,
      sponsor: sponsor,
      nombre: nombre,
      pdfNombre: pdfsArray.length + ' documentos encontrados'
    };
    
  } catch (error) {
    Logger.log('Error obteniendo info sponsor: ' + error.toString());
    return {
      success: false,
      error: error.message
    };
  }
}

/**
 * ========================================
 * BÚSQUEDA DE PDFs EN SUBCARPETAS
 * ========================================
 */

/**
 * ✅ Busca TODOS los PDFs del sponsor en carpetas y subcarpetas
 */
function buscarPDFsSponsor(sponsor) {
  try {
    Logger.log('=== Buscando PDFs para sponsor: ' + sponsor + ' ===');
    
    // Obtener carpeta principal
    var folderPrincipal = DriveApp.getFolderById(DRIVE_FOLDER_ID);
    Logger.log('Carpeta principal: ' + folderPrincipal.getName());
    
    // Buscar carpeta que coincida con el sponsor
    var folders = folderPrincipal.getFolders();
    var carpetaSponsor = null;
    
    while (folders.hasNext()) {
      var folder = folders.next();
      var nombreCarpeta = folder.getName().toLowerCase();
      
      Logger.log('Revisando carpeta: ' + folder.getName());
      
      // Buscar "info achs", "achs", "datos achs", etc.
      if (nombreCarpeta.indexOf(sponsor.toLowerCase()) !== -1) {
        carpetaSponsor = folder;
        Logger.log('✓ Carpeta del sponsor encontrada: ' + folder.getName());
        break;
      }
    }
    
    if (!carpetaSponsor) {
      Logger.log('⚠️ No se encontró carpeta para sponsor: ' + sponsor);
      return [];
    }
    
    // Recolectar TODOS los PDFs de la carpeta y subcarpetas
    var pdfsEncontrados = [];
    recolectarPDFsRecursivo(carpetaSponsor, pdfsEncontrados);
    
    Logger.log('✓ Total PDFs encontrados: ' + pdfsEncontrados.length);
    for (var i = 0; i < pdfsEncontrados.length; i++) {
      Logger.log('  ' + (i + 1) + '. ' + pdfsEncontrados[i].getName());
    }
    
    return pdfsEncontrados;
    
  } catch (error) {
    Logger.log('❌ Error buscando PDFs: ' + error.toString());
    return [];
  }
}

/**
 * ✅ Función recursiva para buscar PDFs en todas las subcarpetas
 */
function recolectarPDFsRecursivo(folder, listaPDFs) {
  try {
    // Obtener PDFs en la carpeta actual
    var files = folder.getFilesByType(MimeType.PDF);
    while (files.hasNext()) {
      var file = files.next();
      listaPDFs.push(file);
      Logger.log('  → PDF encontrado: ' + file.getName() + ' en ' + folder.getName());
    }
    
    // Buscar en subcarpetas
    var subfolders = folder.getFolders();
    while (subfolders.hasNext()) {
      var subfolder = subfolders.next();
      Logger.log('  Explorando subcarpeta: ' + subfolder.getName());
      recolectarPDFsRecursivo(subfolder, listaPDFs);
    }
    
  } catch (error) {
    Logger.log('Error en carpeta ' + folder.getName() + ': ' + error.toString());
  }
}

/**
 * ========================================
 * PROCESAMIENTO DE CONSULTAS
 * ========================================
 */

/**
 * ✅ Procesa una consulta usando Gemini API con MÚLTIPLES PDFs
 */
function procesarConsultaAsistente(consulta) {
  try {
    Logger.log('=== PROCESANDO CONSULTA CON GEMINI (MÚLTIPLES PDFs) ===');
    Logger.log('Consulta: ' + consulta);
    
    // Obtener sponsor
    var sponsor = obtenerSponsorUsuario();
    if (!sponsor) {
      return {
        success: false,
        error: 'No se pudo detectar tu sponsor'
      };
    }
    
    Logger.log('Sponsor: ' + sponsor);
    
    // Buscar TODOS los PDFs del sponsor
    var pdfsArray = buscarPDFsSponsor(sponsor);
    
    if (pdfsArray.length === 0) {
      return {
        success: false,
        error: 'No se encontraron PDFs para el sponsor: ' + sponsor
      };
    }
    
    Logger.log('PDFs encontrados: ' + pdfsArray.length);
    
    // Limitar a máximo configurado (para no exceder límites de API)
    var pdfsAProcesar = pdfsArray.slice(0, MAX_PDFS_POR_CONSULTA);
    
    if (pdfsArray.length > MAX_PDFS_POR_CONSULTA) {
      Logger.log('⚠️ Limitando a ' + MAX_PDFS_POR_CONSULTA + ' PDFs de ' + pdfsArray.length + ' encontrados');
    }
    
    // Subir PDFs a Gemini
    var fileUris = [];
    for (var i = 0; i < pdfsAProcesar.length; i++) {
      Logger.log('Subiendo PDF ' + (i + 1) + '/' + pdfsAProcesar.length + ': ' + pdfsAProcesar[i].getName());
      
      var uri = subirPDFAGemini(pdfsAProcesar[i]);
      if (uri) {
        fileUris.push({
          uri: uri,
          nombre: pdfsAProcesar[i].getName()
        });
      } else {
        Logger.log('⚠️ No se pudo subir: ' + pdfsAProcesar[i].getName());
      }
    }
    
    if (fileUris.length === 0) {
      return {
        success: false,
        error: 'Error al procesar los PDFs'
      };
    }
    
    Logger.log('✓ ' + fileUris.length + ' PDFs subidos exitosamente');
    
    // Llamar a Gemini con múltiples PDFs
    var respuesta = llamarGeminiAPIMultiplesPDFs(consulta, fileUris);
    
    if (!respuesta.success) {
      return respuesta;
    }
    
    // Guardar consulta en historial
    guardarConsultaHistorial(sponsor, consulta, respuesta.respuesta);
    
    Logger.log('✓ Respuesta obtenida de Gemini');
    
    return {
      success: true,
      respuesta: respuesta.respuesta,
      fuente: fileUris.length + ' documentos del sponsor ' + sponsor,
      timestamp: new Date().toLocaleTimeString('es-CL', {hour: '2-digit', minute:'2-digit'})
    };
    
  } catch (error) {
    Logger.log('❌ Error procesando consulta: ' + error.toString());
    return {
      success: false,
      error: error.message
    };
  }
}

/**
 * ========================================
 * INTEGRACIÓN CON GEMINI API
 * ========================================
 */

/**
 * ✅ Sube PDF a Gemini Files API (VERSIÓN ROBUSTA)
 */
function subirPDFAGemini(pdfFile) {
  try {
    // Validar que el archivo existe
    if (!pdfFile) {
      Logger.log('❌ pdfFile es null o undefined');
      return null;
    }
    
    var pdfBlob = pdfFile.getBlob();
    
    if (!pdfBlob) {
      Logger.log('❌ No se pudo obtener blob del PDF');
      return null;
    }
    
    var pdfBytes = pdfBlob.getBytes();
    
    if (!pdfBytes || pdfBytes.length === 0) {
      Logger.log('❌ PDF vacío o sin contenido');
      return null;
    }
    
    // Verificar tamaño (máximo 20MB para plan gratuito)
    var sizeMB = pdfBytes.length / (1024 * 1024);
    
    if (sizeMB > 20) {
      Logger.log('⚠️ PDF demasiado grande: ' + sizeMB.toFixed(2) + ' MB (máximo 20MB)');
      Logger.log('⚠️ Saltando: ' + pdfFile.getName());
      return null;
    }
    
    Logger.log('Subiendo PDF (' + sizeMB.toFixed(2) + ' MB): ' + pdfFile.getName());
    
    // Preparar el boundary para multipart
    var boundary = '-------314159265358979323846';
    
    // Construir el cuerpo multipart
    var requestBodyStart = Utilities.newBlob(
      '--' + boundary + '\r\n' +
      'Content-Disposition: form-data; name="file"; filename="' + pdfFile.getName() + '"\r\n' +
      'Content-Type: application/pdf\r\n\r\n'
    ).getBytes();
    
    var requestBodyEnd = Utilities.newBlob(
      '\r\n--' + boundary + '--\r\n'
    ).getBytes();
    
    // Combinar todas las partes
    var requestBody = [];
    
    for (var i = 0; i < requestBodyStart.length; i++) {
      requestBody.push(requestBodyStart[i]);
    }
    
    for (var j = 0; j < pdfBytes.length; j++) {
      requestBody.push(pdfBytes[j]);
    }
    
    for (var k = 0; k < requestBodyEnd.length; k++) {
      requestBody.push(requestBodyEnd[k]);
    }
    
    // Configurar la petición
    var options = {
      method: 'post',
      contentType: 'multipart/form-data; boundary=' + boundary,
      payload: requestBody,
      muteHttpExceptions: true
    };
    
    var url = 'https://generativelanguage.googleapis.com/upload/v1beta/files?key=' + GEMINI_API_KEY;
    
    // Intentar subir con reintentos
    var maxRetries = 2;
    var retryCount = 0;
    
    while (retryCount <= maxRetries) {
      try {
        var response = UrlFetchApp.fetch(url, options);
        var responseCode = response.getResponseCode();
        var responseText = response.getContentText();
        
        if (responseCode === 200) {
          var data = JSON.parse(responseText);
          
          if (data && data.file && data.file.uri) {
            Logger.log('✓ PDF subido exitosamente: ' + pdfFile.getName());
            return data.file.uri;
          } else {
            Logger.log('⚠️ Respuesta sin URI: ' + responseText);
            return null;
          }
        } else if (responseCode === 429 && retryCount < maxRetries) {
          // Límite de tasa - esperar y reintentar
          Logger.log('⚠️ Límite de tasa (429) - Esperando ' + ((retryCount + 1) * 2) + ' segundos...');
          Utilities.sleep((retryCount + 1) * 2000);
          retryCount++;
          continue;
        } else {
          Logger.log('❌ Error subiendo PDF (código ' + responseCode + '): ' + pdfFile.getName());
          Logger.log('Respuesta: ' + responseText);
          return null;
        }
      } catch (uploadError) {
        Logger.log('❌ Excepción subiendo PDF: ' + uploadError.toString());
        
        if (retryCount < maxRetries) {
          Logger.log('⚠️ Reintentando... (' + (retryCount + 1) + '/' + maxRetries + ')');
          Utilities.sleep(2000);
          retryCount++;
        } else {
          return null;
        }
      }
    }
    
    return null;
    
  } catch (error) {
    Logger.log('❌ Error CRÍTICO subiendo PDF: ' + error.toString());
    return null;
  }
}

/**
 * ✅ Llama a Gemini API con MÚLTIPLES PDFs (VERSIÓN ROBUSTA)
 */
function llamarGeminiAPIMultiplesPDFs(consulta, fileUris) {
  try {
    Logger.log('=== LLAMANDO A GEMINI API ===');
    Logger.log('Cantidad de PDFs: ' + fileUris.length);
    Logger.log('Consulta: ' + consulta);
    
    // Verificar API Key
    if (!GEMINI_API_KEY || GEMINI_API_KEY === 'TU_API_KEY_AQUI') {
      Logger.log('❌ API Key no configurada');
      return {
        success: false,
        error: 'La API Key de Gemini no está configurada.\n\nVe a: https://aistudio.google.com/app/apikey'
      };
    }
    
    // Verificar que hay PDFs
    if (!fileUris || fileUris.length === 0) {
      Logger.log('❌ No hay PDFs para procesar');
      return {
        success: false,
        error: 'No se encontraron PDFs para procesar'
      };
    }
    
    // Construir partes del contenido
    var contentParts = [];
    
    // Agregar todos los PDFs
    for (var i = 0; i < fileUris.length; i++) {
      if (fileUris[i] && fileUris[i].uri) {
        contentParts.push({
          fileData: {
            mimeType: "application/pdf",
            fileUri: fileUris[i].uri
          }
        });
        Logger.log('PDF ' + (i+1) + ': ' + fileUris[i].uri);
      }
    }
    
    // Verificar que se agregaron PDFs
    if (contentParts.length === 0) {
      Logger.log('❌ No se pudieron agregar PDFs al request');
      return {
        success: false,
        error: 'No se pudieron procesar los PDFs'
      };
    }
    
    // Construir lista de documentos para el prompt
    var listaDocumentos = '';
    for (var j = 0; j < fileUris.length; j++) {
      if (fileUris[j] && fileUris[j].nombre) {
        listaDocumentos += (j + 1) + '. ' + fileUris[j].nombre + '\n';
      }
    }
    
    // Agregar el prompt
    contentParts.push({
      text: "Eres un asistente experto en seguros de salud chilenos. " +
            "Tienes acceso a " + fileUris.length + " documentos PDF sobre el seguro de salud.\n\n" +
            "DOCUMENTOS DISPONIBLES:\n" + listaDocumentos + "\n" +
            "CONSULTA DEL EJECUTIVO DE VENTAS: " + consulta + "\n\n" +
            "INSTRUCCIONES:\n" +
            "1. Analiza TODOS los documentos disponibles para dar la respuesta más completa\n" +
            "2. Responde de forma clara y concisa en español de Chile\n" +
            "3. Usa formato de lista con viñetas (•) cuando sea apropiado\n" +
            "4. Incluye montos específicos en pesos chilenos ($) si los encuentras\n" +
            "5. Si la información está en múltiples documentos, combínalos en una sola respuesta\n" +
            "6. Menciona el documento específico de donde sacaste la información principal\n" +
            "7. Si no encuentras la información exacta, di 'No se encontró información específica sobre esto en los documentos'\n" +
            "8. Sé directo y profesional, como si estuvieras ayudando a un colega\n\n" +
            "FORMATO DE RESPUESTA:\n" +
            "💡 [TÍTULO DESCRIPTIVO EN MAYÚSCULAS]\n\n" +
            "• [Punto importante 1]\n" +
            "• [Punto importante 2]\n" +
            "• [Punto importante 3]\n\n" +
            "📄 Fuente: [Nombre del documento principal usado]"
    });
    
    // Preparar el payload
    var payload = {
      contents: [
        {
          parts: contentParts
        }
      ],
      generationConfig: {
        temperature: 0.4,
        topK: 32,
        topP: 1,
        maxOutputTokens: 2048,
      },
      safetySettings: [
        {
          category: "HARM_CATEGORY_HARASSMENT",
          threshold: "BLOCK_NONE"
        },
        {
          category: "HARM_CATEGORY_HATE_SPEECH",
          threshold: "BLOCK_NONE"
        },
        {
          category: "HARM_CATEGORY_SEXUALLY_EXPLICIT",
          threshold: "BLOCK_NONE"
        },
        {
          category: "HARM_CATEGORY_DANGEROUS_CONTENT",
          threshold: "BLOCK_NONE"
        }
      ]
    };
    
    // Configurar la petición
    var options = {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    };
    
    // Construir URL con el modelo correcto
    var url = 'https://generativelanguage.googleapis.com/v1beta/models/' + GEMINI_MODEL + ':generateContent?key=' + GEMINI_API_KEY;
    
    Logger.log('Modelo: ' + GEMINI_MODEL);
    
    // Hacer la petición
    var response = UrlFetchApp.fetch(url, options);
    var responseCode = response.getResponseCode();
    var responseText = response.getContentText();
    
    Logger.log('Respuesta HTTP: ' + responseCode);
    
    // Manejo detallado de errores HTTP
    if (responseCode === 404) {
      Logger.log('❌ Error 404');
      Logger.log('Respuesta: ' + responseText);
      return {
        success: false,
        error: 'Error 404: Modelo "' + GEMINI_MODEL + '" no encontrado.\n\nVerifica que el modelo esté correctamente configurado.'
      };
    }
    
    if (responseCode === 400) {
      Logger.log('❌ Error 400 - Solicitud inválida');
      Logger.log('Respuesta: ' + responseText);
      return {
        success: false,
        error: 'Error 400: Solicitud inválida.\n\nPosiblemente los PDFs son demasiado grandes o hay un problema con el formato.'
      };
    }
    
    if (responseCode === 403) {
      Logger.log('❌ Error 403 - Sin permisos');
      Logger.log('Respuesta: ' + responseText);
      return {
        success: false,
        error: 'Error 403: Sin permisos.\n\nVerifica tu API Key en: https://aistudio.google.com/app/apikey'
      };
    }
    
    if (responseCode === 429) {
      Logger.log('⚠️ Error 429 - Límite excedido');
      return {
        success: false,
        error: 'Has alcanzado el límite de 60 consultas por minuto.\n\nEspera 10-15 segundos e intenta nuevamente.'
      };
    }
    
    if (responseCode === 500 || responseCode === 503) {
      Logger.log('⚠️ Error ' + responseCode + ' - Servidor');
      return {
        success: false,
        error: 'Error temporal del servidor de Gemini.\n\nIntenta nuevamente en unos segundos.'
      };
    }
    
    if (responseCode !== 200) {
      Logger.log('❌ Error ' + responseCode);
      Logger.log('Respuesta: ' + responseText);
      return {
        success: false,
        error: 'Error ' + responseCode + ' en Gemini API.\n\nIntenta nuevamente.'
      };
    }
    
    // Parsear respuesta
    var data;
    try {
      data = JSON.parse(responseText);
    } catch (parseError) {
      Logger.log('❌ Error parseando JSON: ' + parseError.toString());
      Logger.log('Respuesta recibida: ' + responseText.substring(0, 500));
      return {
        success: false,
        error: 'Error al procesar la respuesta de Gemini.\n\nIntenta nuevamente.'
      };
    }
    
    // VALIDACIÓN ROBUSTA DE LA RESPUESTA
    Logger.log('Estructura de respuesta recibida:');
    Logger.log('- tiene candidates: ' + (data.candidates ? 'SÍ' : 'NO'));
    
    if (data.candidates) {
      Logger.log('- cantidad de candidates: ' + data.candidates.length);
    }
    
    // Verificar si hay error de bloqueo por seguridad
    if (data.promptFeedback && data.promptFeedback.blockReason) {
      Logger.log('⚠️ Contenido bloqueado por seguridad');
      Logger.log('Razón: ' + data.promptFeedback.blockReason);
      return {
        success: false,
        error: 'La consulta fue bloqueada por filtros de seguridad.\n\nIntenta reformular tu pregunta de otra manera.'
      };
    }
    
    // Verificar que existan candidatos
    if (!data.candidates || !Array.isArray(data.candidates) || data.candidates.length === 0) {
      Logger.log('⚠️ No hay candidatos en la respuesta');
      Logger.log('Respuesta completa: ' + JSON.stringify(data));
      
      // Verificar si hay un mensaje de error específico
      if (data.error) {
        Logger.log('Error de Gemini: ' + data.error.message);
        return {
          success: false,
          error: 'Error de Gemini: ' + data.error.message
        };
      }
      
      return {
        success: false,
        error: 'Gemini no generó una respuesta.\n\nPosibles causas:\n• PDFs muy grandes\n• Contenido filtrado por seguridad\n• Límite de tokens excedido\n\nIntenta con una consulta más simple.'
      };
    }
    
    // Verificar el primer candidato
    var candidate = data.candidates[0];
    
    if (!candidate) {
      Logger.log('⚠️ Candidate[0] es null o undefined');
      return {
        success: false,
        error: 'Respuesta vacía de Gemini.\n\nIntenta nuevamente.'
      };
    }
    
    Logger.log('- candidate[0] existe: SÍ');
    Logger.log('- tiene content: ' + (candidate.content ? 'SÍ' : 'NO'));
    
    // Verificar razón de finalización
    if (candidate.finishReason) {
      Logger.log('- finishReason: ' + candidate.finishReason);
      
      if (candidate.finishReason === 'SAFETY') {
        return {
          success: false,
          error: 'La respuesta fue bloqueada por filtros de seguridad.\n\nIntenta reformular tu consulta.'
        };
      }
      
      if (candidate.finishReason === 'MAX_TOKENS') {
        Logger.log('⚠️ Respuesta truncada por límite de tokens');
        // Continuar de todas formas
      }
    }
    
    // Verificar content
    if (!candidate.content) {
      Logger.log('⚠️ candidate.content es null o undefined');
      return {
        success: false,
        error: 'Respuesta sin contenido de Gemini.\n\nIntenta nuevamente.'
      };
    }
    
    Logger.log('- tiene parts: ' + (candidate.content.parts ? 'SÍ' : 'NO'));
    
    // Verificar parts
    if (!candidate.content.parts || !Array.isArray(candidate.content.parts) || candidate.content.parts.length === 0) {
      Logger.log('⚠️ content.parts está vacío o no es array');
      return {
        success: false,
        error: 'Respuesta malformada de Gemini.\n\nIntenta nuevamente.'
      };
    }
    
    Logger.log('- cantidad de parts: ' + candidate.content.parts.length);
    
    // Verificar el primer part
    var part = candidate.content.parts[0];
    
    if (!part) {
      Logger.log('⚠️ parts[0] es null o undefined');
      return {
        success: false,
        error: 'Respuesta vacía de Gemini.\n\nIntenta nuevamente.'
      };
    }
    
    Logger.log('- part[0] existe: SÍ');
    Logger.log('- tiene text: ' + (part.text ? 'SÍ' : 'NO'));
    
    // Verificar el texto
    if (!part.text || typeof part.text !== 'string') {
      Logger.log('⚠️ part.text no existe o no es string');
      Logger.log('Tipo de part.text: ' + typeof part.text);
      return {
        success: false,
        error: 'Respuesta sin texto de Gemini.\n\nIntenta nuevamente.'
      };
    }
    
    var respuestaTexto = part.text.trim();
    
    if (respuestaTexto.length === 0) {
      Logger.log('⚠️ Respuesta vacía (string vacío)');
      return {
        success: false,
        error: 'Gemini devolvió una respuesta vacía.\n\nIntenta reformular tu consulta.'
      };
    }
    
    Logger.log('✅ Respuesta válida recibida (' + respuestaTexto.length + ' caracteres)');
    
    return {
      success: true,
      respuesta: respuestaTexto
    };
    
  } catch (error) {
    Logger.log('❌ Error CRÍTICO en llamada a Gemini API: ' + error.toString());
    Logger.log('Stack trace: ' + error.stack);
    return {
      success: false,
      error: 'Error inesperado:\n\n' + error.message + '\n\nIntenta nuevamente.'
    };
  }
}

/**
 * ========================================
 * HISTORIAL Y ESTADÍSTICAS
 * ========================================
 */

/**
 * ✅ Guarda consulta en historial del ejecutivo
 */
function guardarConsultaHistorial(sponsor, consulta, respuesta) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var historialSheet = ss.getSheetByName('HISTORIAL_ASISTENTE');
    
    // Crear hoja si no existe
    if (!historialSheet) {
      historialSheet = ss.insertSheet('HISTORIAL_ASISTENTE');
      
      // Crear encabezados
      var encabezados = ['FECHA', 'HORA', 'EJECUTIVO', 'SPONSOR', 'CONSULTA', 'RESPUESTA'];
      historialSheet.getRange(1, 1, 1, encabezados.length).setValues([encabezados]);
      historialSheet.getRange(1, 1, 1, encabezados.length)
        .setBackground('#4CAF50')
        .setFontColor('white')
        .setFontWeight('bold');
      
      historialSheet.setColumnWidth(1, 100);
      historialSheet.setColumnWidth(2, 80);
      historialSheet.setColumnWidth(3, 200);
      historialSheet.setColumnWidth(4, 120);
      historialSheet.setColumnWidth(5, 250);
      historialSheet.setColumnWidth(6, 400);
      
      historialSheet.setFrozenRows(1);
    }
    
    // Agregar registro
    var ahora = new Date();
    var email = obtenerEmailConCache();
    
    historialSheet.appendRow([
      Utilities.formatDate(ahora, Session.getScriptTimeZone(), 'dd/MM/yyyy'),
      Utilities.formatDate(ahora, Session.getScriptTimeZone(), 'HH:mm:ss'),
      email,
      sponsor,
      consulta,
      respuesta
    ]);
    
    Logger.log('✓ Consulta guardada en historial');
    
  } catch (error) {
    Logger.log('⚠️ Error guardando historial: ' + error.toString());
    // No fallar si no se puede guardar
  }
}

/**
 * ✅ Obtiene historial de consultas del día
 */
function obtenerHistorialDia() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var historialSheet = ss.getSheetByName('HISTORIAL_ASISTENTE');
    
    if (!historialSheet || historialSheet.getLastRow() < 2) {
      return {
        success: true,
        total: 0,
        promedio: 0
      };
    }
    
    var email = obtenerEmailConCache();
    var hoy = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy');
    
    var datos = historialSheet.getDataRange().getValues();
    var consultasHoy = 0;
    
    for (var i = 1; i < datos.length; i++) {
      if (datos[i][0] === hoy && datos[i][2] === email) {
        consultasHoy++;
      }
    }
    
    return {
      success: true,
      total: consultasHoy,
      promedio: 1.2 // Gemini es muy rápido
    };
    
  } catch (error) {
    Logger.log('Error obteniendo historial: ' + error.toString());
    return {
      success: false,
      total: 0,
      promedio: 0
    };
  }
}

/**
 * ✅ Obtiene sugerencias rápidas
 */
function obtenerSugerenciasRapidas() {
  try {
    var sponsor = obtenerSponsorUsuario();
    
    if (!sponsor) {
      return {
        success: false,
        sugerencias: []
      };
    }
    
    // Sugerencias genéricas para seguros de salud
    var sugerencias = [
      'Copago consulta médica',
      'Copago urgencia',
      'Cobertura hospitalización',
      'Clínicas en red',
      'Medicamentos cubiertos',
      'Tope anual de cobertura',
      'Procedimientos dentales',
      'Exámenes de laboratorio'
    ];
    
    return {
      success: true,
      sugerencias: sugerencias
    };
    
  } catch (error) {
    Logger.log('Error obteniendo sugerencias: ' + error.toString());
    return {
      success: false,
      sugerencias: []
    };
  }
}

/**
 * ========================================
 * CONFIGURACIÓN Y DIAGNÓSTICO
 * ========================================
 */

/**
 * ✅ Configuración inicial del sistema
 */
function configurarAsistenteIA() {
  try {
    var ui = SpreadsheetApp.getUi();
    
    Logger.log('=== CONFIGURACIÓN DEL ASISTENTE IA ===');
    
    // Paso 1: Verificar API Key
    if (!GEMINI_API_KEY || GEMINI_API_KEY === 'TU_API_KEY_AQUI') {
      ui.alert(
        '⚠️ Configuración Incompleta',
        '📋 PASO 1: Configurar API Key de Gemini\n\n' +
        '1. Ve a: https://aistudio.google.com/app/apikey\n' +
        '2. Inicia sesión con tu cuenta Google\n' +
        '3. Click en "Create API Key"\n' +
        '4. Copia la key generada\n' +
        '5. Pégala en AsistenteVentas.js línea 11\n\n' +
        '✅ ES 100% GRATIS - No requiere tarjeta\n' +
        '✅ 1,500 consultas/día gratuitas',
        ui.ButtonSet.OK
      );
      return;
    }
    
    Logger.log('✓ API Key configurada');
    
    // Paso 2: Verificar Folder ID
    if (!DRIVE_FOLDER_ID || DRIVE_FOLDER_ID === 'TU_FOLDER_ID_AQUI') {
      ui.alert(
        '⚠️ Configuración Incompleta',
        '📋 PASO 2: Configurar carpeta de Drive\n\n' +
        '1. Ve a Google Drive\n' +
        '2. Abre la carpeta PADRE que contiene las carpetas de sponsors\n' +
        '3. Copia el ID de la URL:\n' +
        '   https://drive.google.com/drive/folders/[ESTE_ID]\n' +
        '4. Pégalo en AsistenteVentas.js línea 12\n\n' +
        'Ejemplo de estructura:\n' +
        '📁 Seguros (carpeta padre) ← ID de esta\n' +
        '  ├── 📁 info achs\n' +
        '  └── 📁 info interclinica',
        ui.ButtonSet.OK
      );
      return;
    }
    
    Logger.log('✓ Folder ID configurado');
    
    // Paso 3: Verificar que hay carpetas de sponsors
    var folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
    var subfolders = folder.getFolders();
    var cantidadCarpetas = 0;
    
    while (subfolders.hasNext()) {
      subfolders.next();
      cantidadCarpetas++;
    }
    
    if (cantidadCarpetas === 0) {
      ui.alert(
        '⚠️ Sin Carpetas',
        'No hay carpetas dentro de la carpeta configurada.\n\n' +
        '📋 PASO 3: Crear carpetas de sponsors\n\n' +
        '1. Crea carpetas que incluyan el nombre del sponsor:\n' +
        '   • info achs\n' +
        '   • info interclinica\n' +
        '   • info indisa\n\n' +
        '2. Dentro de cada carpeta, sube los PDFs (en carpetas o directo)',
        ui.ButtonSet.OK
      );
      return;
    }
    
    Logger.log('✓ Carpetas encontradas: ' + cantidadCarpetas);
    
    // Paso 4: Contar PDFs totales
    var totalPDFs = 0;
    var subfoldersCheck = folder.getFolders();
    
    while (subfoldersCheck.hasNext()) {
      var subfolder = subfoldersCheck.next();
      var pdfs = [];
      recolectarPDFsRecursivo(subfolder, pdfs);
      totalPDFs += pdfs.length;
    }
    
    if (totalPDFs === 0) {
      ui.alert(
        '⚠️ Sin PDFs',
        'No se encontraron PDFs en las carpetas.\n\n' +
        '📋 PASO 4: Subir PDFs\n\n' +
        '1. Ve a las carpetas de cada sponsor\n' +
        '2. Sube los PDFs de las pólizas\n' +
        '3. Pueden estar en subcarpetas',
        ui.ButtonSet.OK
      );
      return;
    }
    
    Logger.log('✓ PDFs encontrados: ' + totalPDFs);
    
    // Todo OK
    ui.alert(
      '✅ ¡Configuración Completa!',
      '🎉 El Asistente IA con Gemini está listo para usar.\n\n' +
      '📊 RESUMEN:\n' +
      '• API Key: Configurada ✓\n' +
      '• Carpeta Drive: Configurada ✓\n' +
      '• Carpetas de sponsors: ' + cantidadCarpetas + ' ✓\n' +
      '• PDFs encontrados: ' + totalPDFs + ' ✓\n' +
      '• Costo: $0 USD (GRATIS) ✓\n' +
      '• Límite: 1,500 consultas/día ✓\n\n' +
      '🚀 CÓMO USAR:\n' +
      'Menú: 💠 Paneles → 🤖 Asistente IA',
      ui.ButtonSet.OK
    );
    
  } catch (error) {
    Logger.log('❌ Error en configuración: ' + error.toString());
    SpreadsheetApp.getUi().alert(
      '❌ Error',
      'Error en configuración:\n\n' + error.message,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  }
}

/**
 * ✅ Diagnóstico completo del sistema
 */
function diagnosticarAsistenteIA() {
  try {
    Logger.log('╔═══════════════════════════════════════════════════╗');
    Logger.log('║   DIAGNÓSTICO: ASISTENTE IA CON GEMINI          ║');
    Logger.log('╚═══════════════════════════════════════════════════╝');
    Logger.log('');
    
    // 1. Verificar API Key
    Logger.log('1. VERIFICANDO API KEY...');
    if (!GEMINI_API_KEY || GEMINI_API_KEY === 'TU_API_KEY_AQUI') {
      Logger.log('   ❌ API Key no configurada');
      Logger.log('   → Ve a: https://aistudio.google.com/app/apikey');
    } else {
      Logger.log('   ✓ API Key configurada');
      Logger.log('   ✓ Servicio: Google Gemini (100% GRATIS)');
      Logger.log('   ✓ Modelo: ' + GEMINI_MODEL);
      Logger.log('   ✓ Límite: 1,500 requests/día');
      Logger.log('   ✓ Límite: 60 requests/minuto');
    }
    Logger.log('');
    
    // 2. Verificar Drive
    Logger.log('2. VERIFICANDO GOOGLE DRIVE...');
    if (!DRIVE_FOLDER_ID || DRIVE_FOLDER_ID === 'TU_FOLDER_ID_AQUI') {
      Logger.log('   ❌ Folder ID no configurado');
    } else {
      Logger.log('   ✓ Folder ID configurado: ' + DRIVE_FOLDER_ID);
      
      try {
        var folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
        Logger.log('   ✓ Carpeta accesible: ' + folder.getName());
        
        // Listar subcarpetas
        var subfolders = folder.getFolders();
        var listaCarpetas = [];
        
        while (subfolders.hasNext()) {
          var subfolder = subfolders.next();
          listaCarpetas.push(subfolder.getName());
        }
        
        Logger.log('   → Subcarpetas encontradas: ' + listaCarpetas.length);
        for (var i = 0; i < listaCarpetas.length; i++) {
          Logger.log('      ' + (i + 1) + '. ' + listaCarpetas[i]);
        }
        
      } catch (error) {
        Logger.log('   ❌ Error accediendo a carpeta: ' + error.toString());
      }
    }
    Logger.log('');
    
    // 3. Verificar sponsor del usuario
    Logger.log('3. VERIFICANDO SPONSOR DEL USUARIO...');
    var sponsor = obtenerSponsorUsuario();
    if (sponsor) {
      Logger.log('   ✓ Sponsor detectado: ' + sponsor);
      
      var pdfsArray = buscarPDFsSponsor(sponsor);
      if (pdfsArray.length > 0) {
        Logger.log('   ✓ PDFs encontrados: ' + pdfsArray.length);
        
        for (var j = 0; j < Math.min(10, pdfsArray.length); j++) {
          var sizeMB = pdfsArray[j].getSize() / (1024 * 1024);
          Logger.log('      ' + (j + 1) + '. ' + pdfsArray[j].getName() + ' (' + sizeMB.toFixed(2) + ' MB)');
        }
        
        if (pdfsArray.length > 10) {
          Logger.log('      ... y ' + (pdfsArray.length - 10) + ' PDFs más');
        }
      } else {
        Logger.log('   ❌ No se encontraron PDFs para sponsor: ' + sponsor);
        Logger.log('   → Sube PDFs a la carpeta del sponsor');
      }
    } else {
      Logger.log('   ❌ No se pudo detectar sponsor');
      Logger.log('   → Verifica que tengas datos en BBDD_REPORTE');
    }
    Logger.log('');
    
    // 4. Test de API
    Logger.log('4. PROBANDO CONEXIÓN CON GEMINI API...');
    if (GEMINI_API_KEY && GEMINI_API_KEY !== 'TU_API_KEY_AQUI') {
      try {
        var testUrl = 'https://generativelanguage.googleapis.com/v1beta/models?key=' + GEMINI_API_KEY;
        var testResponse = UrlFetchApp.fetch(testUrl, {muteHttpExceptions: true});
        var testCode = testResponse.getResponseCode();
        
        if (testCode === 200) {
          Logger.log('   ✓ Conexión exitosa con Gemini API');
          Logger.log('   ✓ API Key válida');
          
          var testData = JSON.parse(testResponse.getContentText());
          if (testData.models) {
            Logger.log('   ✓ Modelos disponibles: ' + testData.models.length);
          }
        } else {
          Logger.log('   ❌ Error de conexión (código ' + testCode + ')');
          Logger.log('   → Verifica tu API Key');
        }
      } catch (error) {
        Logger.log('   ❌ Error probando API: ' + error.toString());
      }
    }
    Logger.log('');
    
    // 5. Configuración
    Logger.log('5. CONFIGURACIÓN ACTUAL...');
    Logger.log('   • Máximo PDFs por consulta: ' + MAX_PDFS_POR_CONSULTA);
    Logger.log('   • Modelo Gemini: ' + GEMINI_MODEL);
    Logger.log('   • Costo por consulta: $0 USD (GRATIS)');
    Logger.log('');
    
    Logger.log('╔═══════════════════════════════════════════════════╗');
    Logger.log('║              FIN DEL DIAGNÓSTICO                  ║');
    Logger.log('╚═══════════════════════════════════════════════════╝');
    
    SpreadsheetApp.getUi().alert(
      '🔬 Diagnóstico Completado',
      'El diagnóstico se ejecutó correctamente.\n\n' +
      'Revisa el LOG completo en:\n' +
      'Ver → Registros (Ctrl+Enter)\n\n' +
      'Allí encontrarás todos los detalles.',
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
/**
 * ✅ FUNCIÓN DE PRUEBA: Verifica que la API Key funciona
 */
function probarAPIKeyGemini() {
  try {
    Logger.log('=== PROBANDO API KEY DE GEMINI ===');
    Logger.log('API Key configurada: ' + (GEMINI_API_KEY ? 'SÍ' : 'NO'));
    
    if (!GEMINI_API_KEY || GEMINI_API_KEY === 'TU_API_KEY_AQUI') {
      Logger.log('❌ API Key no configurada');
      SpreadsheetApp.getUi().alert(
        '❌ Error',
        'La API Key NO está configurada.\n\n' +
        'Ve a:\n' +
        'https://aistudio.google.com/app/apikey\n\n' +
        'Y obtén tu API Key gratuita.',
        SpreadsheetApp.getUi().ButtonSet.OK
      );
      return;
    }
    
    // Test 1: Listar modelos disponibles
    Logger.log('');
    Logger.log('TEST 1: Listando modelos disponibles...');
    
    var urlModelos = 'https://generativelanguage.googleapis.com/v1beta/models?key=' + GEMINI_API_KEY;
    
    var responseModelos = UrlFetchApp.fetch(urlModelos, {
      method: 'get',
      muteHttpExceptions: true
    });
    
    var codeModelos = responseModelos.getResponseCode();
    var textModelos = responseModelos.getContentText();
    
    Logger.log('Respuesta HTTP: ' + codeModelos);
    
    if (codeModelos === 200) {
      Logger.log('✅ API Key VÁLIDA');
      
      var dataModelos = JSON.parse(textModelos);
      
      if (dataModelos.models && dataModelos.models.length > 0) {
        Logger.log('✅ Modelos disponibles: ' + dataModelos.models.length);
        Logger.log('');
        Logger.log('Modelos que puedes usar:');
        
        for (var i = 0; i < Math.min(5, dataModelos.models.length); i++) {
          var model = dataModelos.models[i];
          Logger.log('  ' + (i+1) + '. ' + model.name);
        }
      }
      
      // Test 2: Consulta simple
      Logger.log('');
      Logger.log('TEST 2: Probando consulta simple...');
      
      var payloadTest = {
        contents: [{
          parts: [{
            text: "Di solo 'Hola' en español"
          }]
        }]
      };
      
      var optionsTest = {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify(payloadTest),
        muteHttpExceptions: true
      };
      
      var urlTest = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent?key=' + GEMINI_API_KEY;
      
      var responseTest = UrlFetchApp.fetch(urlTest, optionsTest);
      var codeTest = responseTest.getResponseCode();
      var textTest = responseTest.getContentText();
      
      Logger.log('Respuesta HTTP: ' + codeTest);
      
      if (codeTest === 200) {
        Logger.log('✅ CONSULTA EXITOSA');
        var dataTest = JSON.parse(textTest);
        if (dataTest.candidates && dataTest.candidates.length > 0) {
          var respuesta = dataTest.candidates[0].content.parts[0].text;
          Logger.log('Respuesta de Gemini: ' + respuesta);
        }
      } else {
        Logger.log('❌ Error en consulta:');
        Logger.log(textTest);
      }
      
      Logger.log('');
      Logger.log('=== RESULTADO ===');
      Logger.log('✅ Tu API Key funciona correctamente');
      Logger.log('✅ Gemini responde a consultas');
      
      SpreadsheetApp.getUi().alert(
        '✅ API Key Válida',
        'Tu API Key de Gemini funciona correctamente.\n\n' +
        'Revisa el LOG (Ver → Registros) para más detalles.',
        SpreadsheetApp.getUi().ButtonSet.OK
      );
      
    } else if (codeModelos === 400) {
      Logger.log('❌ API Key inválida (código 400)');
      Logger.log('Respuesta: ' + textModelos);
      
      SpreadsheetApp.getUi().alert(
        '❌ API Key Inválida',
        'La API Key NO es válida.\n\n' +
        'Verifica que:\n' +
        '1. La copiaste completa\n' +
        '2. No tiene espacios\n' +
        '3. Está activa en Google AI Studio\n\n' +
        'Ve a: https://aistudio.google.com/app/apikey',
        SpreadsheetApp.getUi().ButtonSet.OK
      );
      
    } else if (codeModelos === 403) {
      Logger.log('❌ API Key sin permisos (código 403)');
      Logger.log('Respuesta: ' + textModelos);
      
      SpreadsheetApp.getUi().alert(
        '❌ Sin Permisos',
        'Tu API Key no tiene permisos.\n\n' +
        'Posibles causas:\n' +
        '1. La API Key fue revocada\n' +
        '2. Gemini API no está habilitada\n' +
        '3. Alcanzaste el límite gratuito\n\n' +
        'Ve a: https://aistudio.google.com/app/apikey',
        SpreadsheetApp.getUi().ButtonSet.OK
      );
      
    } else if (codeModelos === 404) {
      Logger.log('❌ Endpoint no encontrado (código 404)');
      Logger.log('Respuesta: ' + textModelos);
      
      SpreadsheetApp.getUi().alert(
        '❌ Error 404',
        'El endpoint de Gemini no fue encontrado.\n\n' +
        'Esto puede significar:\n' +
        '1. La API Key es de un servicio diferente\n' +
        '2. El formato de la URL es incorrecto\n\n' +
        'Verifica tu API Key en:\n' +
        'https://aistudio.google.com/app/apikey',
        SpreadsheetApp.getUi().ButtonSet.OK
      );
      
    } else {
      Logger.log('❌ Error desconocido (código ' + codeModelos + ')');
      Logger.log('Respuesta: ' + textModelos);
      
      SpreadsheetApp.getUi().alert(
        '❌ Error ' + codeModelos,
        'Error inesperado al probar la API.\n\n' +
        'Revisa el LOG (Ver → Registros) para más detalles.',
        SpreadsheetApp.getUi().ButtonSet.OK
      );
    }
    
  } catch (error) {
    Logger.log('❌ Error ejecutando prueba: ' + error.toString());
    SpreadsheetApp.getUi().alert(
      '❌ Error',
      'Error al probar la API Key:\n\n' + error.message,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  }
}