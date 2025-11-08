/**
 * ========================================
 * MÓDULO: MENÚ CON SISTEMA DE ROLES
 * ========================================
 * 
 * ✅ SOLUCIÓN AL PROBLEMA DE DETECCIÓN DE EMAIL
 * Usa una combinación de:
 * 1. Trigger simple onOpen() para carga rápida
 * 2. UserProperties para recordar el email entre sesiones
 * 3. Activación manual la primera vez
 */

// Configuración de seguridad para supervisores
const CONFIG_SEGURIDAD = {
  PASSWORD: 'admin123',
  INTENTOS_MAXIMOS: 3
};

/**
 * ✅ NUEVA FUNCIÓN: onOpen mejorado con caché de usuario
 * Si no puede obtener el email, usa el email guardado de sesiones anteriores
 */
function onOpen() {
  try {
    var ui = SpreadsheetApp.getUi();
    var email = obtenerEmailConCache();
    
    Logger.log('=== CARGA DE MENÚ ===');
    Logger.log('Usuario: ' + (email || 'NO DETECTADO'));
    
    if (!email) {
      Logger.log('⚠️ No se pudo obtener email - Mostrando menú de activación');
      crearMenuActivacion(ui);
      return;
    }
    
    // Obtener rol del usuario desde CONFIG_PERFILES
    var rol = obtenerRolUsuario(email);
    Logger.log('Rol detectado: ' + rol);
    
    // Crear menú según el rol
    if (rol === 'SUPERVISOR') {
      crearMenuSupervisor(ui);
      Logger.log('✓ Menú de SUPERVISOR cargado');
    } else if (rol === 'EJECUTIVO') {
      crearMenuEjecutivo(ui);
      Logger.log('✓ Menú de EJECUTIVO cargado');
    } else {
      // Usuario no encontrado o sin rol
      crearMenuBasico(ui);
      Logger.log('⚠️ Usuario sin rol definido - Menú básico cargado');
    }
    
    // Ejecutar inicialización en segundo plano (sin ventanas)
    ejecutarInicializacionSilenciosa();
    
  } catch (error) {
    Logger.log('Error en onOpen: ' + error.toString());
    // En caso de error, mostrar menú básico
    var ui = SpreadsheetApp.getUi();
    crearMenuActivacion(ui);
  }
}

/**
 * ✅ NUEVA FUNCIÓN: Obtiene email con sistema de caché
 * 1. Intenta obtener el email actual
 * 2. Si falla, busca el email guardado de sesiones anteriores
 * 3. Si no hay email guardado, devuelve null
 */
function obtenerEmailConCache() {
  try {
    // Intentar obtener email actual
    var email = obtenerEmailUsuarioRobusto();
    
    if (email && email.length > 0) {
      // Email obtenido correctamente, guardarlo para futuras sesiones
      var props = PropertiesService.getUserProperties();
      props.setProperty('USER_EMAIL_CACHE', email);
      Logger.log('✓ Email obtenido y guardado en caché: ' + email);
      return email;
    }
    
    // Si no se pudo obtener, intentar usar el email en caché
    var props = PropertiesService.getUserProperties();
    var emailCache = props.getProperty('USER_EMAIL_CACHE');
    
    if (emailCache && emailCache.length > 0) {
      Logger.log('⚠️ Email no obtenido, usando caché: ' + emailCache);
      return emailCache;
    }
    
    // No hay email actual ni en caché
    Logger.log('❌ No se pudo obtener email (ni actual ni caché)');
    return null;
    
  } catch (error) {
    Logger.log('Error en obtenerEmailConCache: ' + error.toString());
    return null;
  }
}

/**
 * ✅ NUEVA FUNCIÓN: Activar cuenta manualmente
 * Cuando el usuario ejecuta esto, se guarda su email para futuras sesiones
 */
function activarMiCuenta() {
  try {
    var ui = SpreadsheetApp.getUi();
    
    Logger.log('=== ACTIVACIÓN MANUAL DE CUENTA ===');
    
    // Obtener email del usuario
    var email = obtenerEmailUsuarioRobusto();
    
    if (!email) {
      ui.alert(
        '🛑 Error',
        'No se pudo detectar tu email.\n\n' +
        'Esto puede ocurrir si:\n' +
        '1. El archivo no está en Google Workspace\n' +
        '2. No has autorizado el script\n\n' +
        'Contacta al administrador.',
        ui.ButtonSet.OK
      );
      return;
    }
    
    // Guardar email en caché
    var props = PropertiesService.getUserProperties();
    props.setProperty('USER_EMAIL_CACHE', email);
    
    // Obtener rol
    var rol = obtenerRolUsuario(email);
    
    var mensaje = '✔️ CUENTA ACTIVADA\n\n';
    mensaje += '📧 Email: ' + email + '\n';
    mensaje += '👤 Rol: ' + rol + '\n\n';
    
    if (rol === 'NO_ENCONTRADO') {
      mensaje += '⚠️ Tu usuario NO está registrado en CONFIG_PERFILES.\n\n';
      mensaje += 'Contacta al supervisor para que te asigne un rol.\n\n';
    } else {
      mensaje += '✔️ Tu cuenta está configurada correctamente.\n\n';
    }
    
    mensaje += '🔄 RECARGA EL ARCHIVO (F5) para ver tu menú personalizado.';
    
    ui.alert('✔️ Activación Exitosa', mensaje, ui.ButtonSet.OK);
    
    Logger.log('✔️ Cuenta activada para: ' + email + ' (' + rol + ')');
    
  } catch (error) {
    Logger.log('Error en activarMiCuenta: ' + error.toString());
    SpreadsheetApp.getUi().alert(
      '❌ Error',
      'Error activando cuenta:\n\n' + error.message,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  }
}

/**
 * ✅ NUEVA FUNCIÓN: Menú de activación
 * Se muestra cuando no se puede detectar el usuario automáticamente
 */
function crearMenuActivacion(ui) {
  ui.createMenu('▶️ Activar Sistema')
    .addItem('🟢 Activar Mi Cuenta', 'activarMiCuenta')
    .addSeparator()
    .addItem('⚙️ Diagnosticar Sistema', 'diagnosticarProblemaLorena')
    .addItem('❓ ¿Por qué veo esto?', 'explicarMenuActivacion')
    .addToUi();
  
  Logger.log('✓ Menú de activación cargado');
}

/**
 * ✅ NUEVA FUNCIÓN: Explicación del menú de activación
 */
function explicarMenuActivacion() {
  var ui = SpreadsheetApp.getUi();
  
  var mensaje = '🧭 MENÚ DE ACTIVACIÓN\n\n';
  mensaje += 'ℹ️ Estás viendo este menú porque el sistema no pudo detectar tu email automáticamente.\n\n';
  mensaje += '━━━━━━━━━━━━━━━━━━━━━━\n\n';
  mensaje += '💡 SOLUCIÓN:\n\n';
  mensaje += '1️⃣ Haz clic en "▶️ Activar Mi Cuenta"\n';
  mensaje += '2️⃣ Autoriza el script cuando te lo pida\n';
  mensaje += '3️⃣ 🔄 Recarga el archivo (F5)\n';
  mensaje += '4️⃣ ✅ Tu menú personalizado aparecerá\n\n';
  mensaje += '━━━━━━━━━━━━━━━━━━━━━━\n\n';
  mensaje += '📌 Esto solo necesitas hacerlo UNA VEZ.\n';
  mensaje += 'Después, tu menú se cargará automáticamente.';

  ui.alert('ℹ️ Información', mensaje, ui.ButtonSet.OK);
}

/**
 * Crea el menú completo para SUPERVISORES
 */
function crearMenuSupervisor(ui) {
  ui.createMenu('👨‍🏫 Gestión Supervisores')
    .addItem('📥 Carga Inicial (Copiar y Distribuir)', 'cargarDatosDesdeLink')
    .addItem('📥 Cargar Base Adicional (Excel)', 'cargarYDistribuirDesdeExcel')
    .addSeparator()
    .addItem('🧾 Generar Resumen', 'generarResumenManualMenu')
    .addItem('📚 Generar Reporte (BBDD_REPORTE)', 'generarReporteManualMenu')
    .addItem('📈 Crear PRODUCTIVIDAD', 'crearHojaProductividad')
    .addItem('☎️ Crear LLAMADAS', 'crearTablaLlamadas')
    .addSeparator()
    .addItem('📑 Ordenar Hojas', 'ordenarHojasPorGrupo')
    .addItem('🧹 Limpiar Filas en Blanco', 'limpiarFilasEnBlancoManual')
    .addSeparator()
    .addItem('🔍 Ver CONFIG_PERFILES', 'mostrarConfigPerfiles')
    .addItem('🧑‍💻 Actualizar CONFIG_PERFILES', 'crearConfigPerfilesManual')
    .addItem('➕ Agregar Usuario Manual', 'agregarUsuarioManual')
    .addItem('🔁 Sincronizar Usuarios', 'sincronizarUsuariosConAcceso')
    .addSeparator()
    .addItem('📚 Configurar Links Seguros', 'crearHojaConfigLinksSeguros')
    .addItem('🤖 Configurar Asistente IA', 'configurarAsistenteIA')  // ✅ NUEVO
    .addSeparator()
    .addItem('👨🏼‍💻 Gestionar Triggers', 'gestionarTriggers')
    .addItem('🤹🏼‍♂️ Diagnosticar Perfiles', 'diagnosticarSistemaPerfiles')
    .addItem('🔬 Diagnosticar Sistema Seguros', 'diagnosticarSistemaSeguros')
    .addItem('🧪 Diagnosticar Asistente IA', 'diagnosticarAsistenteIA')  // ✅ NUEVO
    .addToUi();
  
  // Menú para Paneles
  ui.createMenu('💠 Paneles')
    .addItem('📞 Abrir Panel de Llamadas', 'mostrarPanel')
    .addItem('⛵️ Navegación de Hojas', 'mostrarPanelNavegacion')
    .addSeparator()
    .addItem('📚 Consultar Seguro Sponsor', 'abrirNotebookSeguro')
    .addItem('🤖 Asistente IA', 'mostrarAsistenteVentas')  // ✅ NUEVO
    .addToUi();
}

/**
 * Crea el menú limitado para EJECUTIVOS
 */
function crearMenuEjecutivo(ui) {
  ui.createMenu('💠 Paneles')
    .addItem('📞 Abrir Panel de Llamadas', 'mostrarPanel')
    .addSeparator()
    .addItem('🧑‍💼 Información', 'mostrarInfoEjecutivo')
    .addItem('👨‍🔧 Diagnosticar Perfiles', 'diagnosticarSistemaPerfiles')
    .addSeparator()
    .addItem('📚 Consultar Seguro Sponsor', 'abrirNotebookSeguro')
    .addItem('🤖 Asistente IA', 'mostrarAsistenteVentas')  // ✅ NUEVO
    .addToUi();
  
  // Menú de Navegación (para ejecutivos también)
  ui.createMenu('⛵️ Navegación')
    .addItem('⛵️ Panel de Navegación', 'mostrarPanelNavegacion')
    .addToUi();
}

/**
 * Crea un menú básico para usuarios sin rol definido
 */
function crearMenuBasico(ui) {
  ui.createMenu('⚠️ Sistema')
    .addItem('📞 Abrir Panel de Llamadas', 'mostrarPanel')
    .addSeparator()
    .addItem('🚫 ¿Por qué no tengo acceso?', 'diagnosticarAccesoUsuario')
    .addItem('👤 Ver mis datos detectados', 'mostrarDatosUsuarioActual')
    .addItem('🔎 Diagnóstico Completo', 'diagnosticarSistemaPerfiles')
    .addSeparator()
    .addItem('🔒 Sin permisos asignados', 'mostrarMensajeSinPermisos')
    .addItem('🧭 Diagnosticar Perfiles', 'diagnosticarSistemaPerfiles')
    .addItem('🔓 Activar Mi Cuenta', 'activarMiCuenta')
    .addSeparator()
    .addItem('📚 Consultar Seguro Sponsor', 'abrirNotebookSeguro')
    .addItem('🤖 Asistente IA', 'mostrarAsistenteVentas')  // ✅ NUEVO
    .addToUi();
  
  // Menú de Navegación (disponible para todos)
  ui.createMenu('⛵️ Navegación')
    .addItem('⛵️ Panel de Navegación', 'mostrarPanelNavegacion')
    .addToUi();
}

/**
 * ✅ NUEVA FUNCIÓN: Genera RESUMEN desde el menú
 */
function generarResumenManualMenu() {
  try {
    var ui = SpreadsheetApp.getUi();
    
    var respuesta = ui.alert(
      '🧾 Generar Resumen',
      '¿Deseas generar/actualizar la hoja RESUMEN?\n\n' +
      'Esto consolidará los datos de BBDD_REPORTE.',
      ui.ButtonSet.YES_NO
    );
    
    if (respuesta !== ui.Button.YES) {
      return;
    }
    
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var bddSheet = ss.getSheetByName('BBDD_REPORTE');
    
    if (!bddSheet) {
      ui.alert('❌ Error', 'No se encontró la hoja BBDD_REPORTE.\n\nDebes ejecutar la distribución primero.', ui.ButtonSet.OK);
      return;
    }
    
    if (bddSheet.getLastRow() < 2) {
      ui.alert('❌ Error', 'BBDD_REPORTE está vacía.\n\nDebes cargar datos primero.', ui.ButtonSet.OK);
      return;
    }
    
    // Llamar a la función de generación
    if (typeof generarResumenAutomatico === 'function') {
      generarResumenAutomatico(ss);
    } else {
      throw new Error('La función generarResumenAutomatico no está disponible');
    }
    
    ui.alert('✅ Completado', 'Resumen generado exitosamente', ui.ButtonSet.OK);
    
  } catch (error) {
    Logger.log('Error en generarResumenManualMenu: ' + error.toString());
    SpreadsheetApp.getUi().alert('❌ Error', 'Error al generar resumen:\n\n' + error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * ✅ NUEVA FUNCIÓN: Genera BBDD_REPORTE desde el menú
 */
function generarReporteManualMenu() {
  try {
    var ui = SpreadsheetApp.getUi();
    
    var respuesta = ui.alert(
      '📚 Generar Reporte (BBDD_REPORTE)',
      '¿Deseas generar/actualizar la hoja BBDD_REPORTE?\n\n' +
      'Esto consolidará TODAS las hojas de ejecutivos.',
      ui.ButtonSet.YES_NO
    );
    
    if (respuesta !== ui.Button.YES) {
      return;
    }
    
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // Llamar a la función de generación
    if (typeof crearOActualizarReporteAutomatico === 'function') {
      crearOActualizarReporteAutomatico(ss);
    } else {
      throw new Error('La función crearOActualizarReporteAutomatico no está disponible');
    }
    
    ui.alert('✅ Completado', 'BBDD_REPORTE generado exitosamente', ui.ButtonSet.OK);
    
  } catch (error) {
    Logger.log('Error en generarReporteManualMenu: ' + error.toString());
    SpreadsheetApp.getUi().alert('❌ Error', 'Error al generar reporte:\n\n' + error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * Muestra información para ejecutivos
 */
function mostrarInfoEjecutivo() {
  var ui = SpreadsheetApp.getUi();
  var email = obtenerEmailConCache();
  var hojaAsignada = obtenerHojaAsignada(email);
  
  var mensaje = '👤 INFORMACIÓN DEL USUARIO\n\n';
  mensaje += '📧 Email: ' + email + '\n';
  mensaje += '👤 Rol: EJECUTIVO\n';
  mensaje += '📄 Hoja asignada: ' + (hojaAsignada || 'No asignada') + '\n\n';
  mensaje += '📞 Usa el Panel de Llamadas para registrar tus gestiones.\n\n';
  mensaje += '⚠️ Si tienes problemas, contacta a tu supervisor.';

  ui.alert('ℹ️ Información del Usuario', mensaje, ui.ButtonSet.OK);
}

/**
 * Muestra mensaje para usuarios sin permisos
 */
function mostrarMensajeSinPermisos() {
  var ui = SpreadsheetApp.getUi();
  var email = obtenerEmailConCache();
  
  var mensaje = '⛔ NO TIENES PERMISOS ASIGNADOS\n\n';
  mensaje += '📧 Tu email: ' + (email || 'NO DETECTADO') + '\n\n';

  if (!email) {
    mensaje += '⚠️ No se pudo detectar tu email automáticamente.\n\n';
    mensaje += '🛠️ SOLUCIÓN:\n';
    mensaje += '1. Haz clic en "⚡ Activar Mi Cuenta"\n';
    mensaje += '2. 🔄 Recarga el archivo (F5)\n';
  } else {
    mensaje += '🚫 Tu usuario no está registrado en CONFIG_PERFILES.\n\n';
    mensaje += '📩 Por favor contacta a tu supervisor para que te asigne permisos.';
  }

  ui.alert('🔒 Sin Permisos', mensaje, ui.ButtonSet.OK);
}

/**
 * ✅ Función para mostrar el panel lateral de llamadas
 * Disponible para TODOS los usuarios
 */
function mostrarPanel() {
  try {
    var html = HtmlService.createHtmlOutputFromFile('Panel')
      .setTitle('🧭 Panel de Control')
      .setWidth(350);
    SpreadsheetApp.getUi().showSidebar(html);
  } catch (error) {
    Logger.log('❌ Error mostrando panel: ' + error.toString());
    SpreadsheetApp.getUi().alert(
      '⚠️ Error',
      'No se pudo abrir el 📞 Panel de Llamadas.\n\n💥 Detalle del error:\n' + error.message,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  }
}

/**
 * ✅ Obtiene la hoja asignada a un usuario
 */
function obtenerHojaAsignada(email) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var configSheet = ss.getSheetByName('CONFIG_PERFILES');
    
    if (!configSheet) {
      return null;
    }
    
    var ultimaFila = configSheet.getLastRow();
    if (ultimaFila < 2) {
      return null;
    }
    
    var datos = configSheet.getRange(2, 1, ultimaFila - 1, 4).getValues();
    
    for (var i = 0; i < datos.length; i++) {
      var emailFila = datos[i][1];
      
      if (emailFila && emailFila.toString().trim().toLowerCase() === email.toLowerCase()) {
        return datos[i][3] || null; // Columna 4: HOJA_ASIGNADA
      }
    }
    
    return null;
    
  } catch (error) {
    Logger.log('Error obteniendo hoja asignada: ' + error.toString());
    return null;
  }
}

/**
 * Inicialización silenciosa en segundo plano
 */
function ejecutarInicializacionSilenciosa() {
  try {
    Logger.log('=== INICIALIZACIÓN SILENCIOSA ===');
    Logger.log('Fecha: ' + new Date());
    
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // Generar resumen automáticamente (sin notificaciones)
    generarResumenAutomatico(ss);
    
    Logger.log('✓ Sistema inicializado correctamente');
    
  } catch (error) {
    Logger.log('⚠️ Error en inicialización: ' + error.toString());
  }
}

// ... (resto de funciones existentes como crearConfigPerfilesManual, mostrarConfigPerfiles, etc.)