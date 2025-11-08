/**
 * ARCHIVO: creaproductividad.js - VERSIÓN CON POSICIONAMIENTO DINÁMICO
 * CORRECCIÓN: Las tablas ahora se posicionan dinámicamente según el espacio usado
 */

function crearHojaProductividad() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const bddSheet = spreadsheet.getSheetByName('BBDD_REPORTE');
    
    if (!bddSheet) {
      console.log('Error: No existe BBDD_REPORTE');
      SpreadsheetApp.getUi().alert('❌ Error', 'No existe la hoja BBDD_REPORTE.\n\nDebes ejecutar la distribución primero.', SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }
    
    let prodSheet = spreadsheet.getSheetByName('PRODUCTIVIDAD');
    if (prodSheet) {
      spreadsheet.deleteSheet(prodSheet);
    }
    
    prodSheet = spreadsheet.insertSheet('PRODUCTIVIDAD');
    
    const datos = bddSheet.getDataRange().getValues();
    const headers = datos[0];
    
    console.log('=== CREANDO HOJA PRODUCTIVIDAD ===');
    console.log('Total de filas en BBDD_REPORTE: ' + datos.length);
    
    const ejecutivoIndex = headers.indexOf('EJECUTIVO');
    const estadoIndex = headers.indexOf('ESTADO');
    const clinicaIndex = headers.findIndex(h => /CLINICA|CLINIC|CENTRO/i.test(h));
    
    if (ejecutivoIndex === -1) {
      console.log('Error: No se encontró columna EJECUTIVO');
      SpreadsheetApp.getUi().alert('❌ Error', 'No se encontró la columna EJECUTIVO en BBDD_REPORTE', SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }
    
    if (estadoIndex === -1) {
      console.log('Error: No se encontró columna ESTADO');
      SpreadsheetApp.getUi().alert('❌ Error', 'No se encontró la columna ESTADO en BBDD_REPORTE', SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }
    
    console.log('Columna EJECUTIVO: ' + columnNumberToLetter(ejecutivoIndex + 1));
    console.log('Columna ESTADO: ' + columnNumberToLetter(estadoIndex + 1));
    if (clinicaIndex !== -1) {
      console.log('Columna CLINICA: ' + columnNumberToLetter(clinicaIndex + 1));
    }
    
    // Crear objeto con referencias dinámicas de columnas
    const colRefs = {
      ejecutivo: columnNumberToLetter(ejecutivoIndex + 1),
      estado: columnNumberToLetter(estadoIndex + 1),
      clinica: clinicaIndex !== -1 ? columnNumberToLetter(clinicaIndex + 1) : null
    };
    
    const ejecutivos = new Set();
    const clinicas = new Set();
    const estados = ['Cerrado', 'En Gestión', 'Interesado', 'No Contactado', 'Sin Gestión', 'Sin Interés'];
    
    for (let i = 1; i < datos.length; i++) {
      if (datos[i][ejecutivoIndex] && datos[i][ejecutivoIndex].toString().trim() !== '') {
        ejecutivos.add(datos[i][ejecutivoIndex].toString().trim());
      }
      if (clinicaIndex !== -1 && datos[i][clinicaIndex] && datos[i][clinicaIndex].toString().trim() !== '') {
        clinicas.add(datos[i][clinicaIndex].toString().trim());
      }
    }
    
    const listaEjecutivos = Array.from(ejecutivos).sort();
    const listaClinicas = Array.from(clinicas).sort();
    
    console.log('Ejecutivos únicos: ' + listaEjecutivos.length);
    console.log('Clínicas únicas: ' + listaClinicas.length);
    
    if (listaEjecutivos.length === 0) {
      console.log('ERROR: No se encontraron ejecutivos');
      SpreadsheetApp.getUi().alert('❌ Error', 'No se encontraron ejecutivos en BBDD_REPORTE', SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }
    
    // ⭐ POSICIONAMIENTO DINÁMICO DE TABLAS
    let filaActual = 1;
    
    // TABLA 1: Ejecutivos por Estado
    console.log('Creando TABLA 1 en fila ' + filaActual + '...');
    const filaFinTabla1 = crearTablaEjecutivoPorEstado(prodSheet, listaEjecutivos, estados, filaActual, 1, colRefs);
    console.log('✓ TABLA 1 completada. Última fila: ' + filaFinTabla1);
    
    // TABLA 2: Métricas por Ejecutivo (3 filas después de Tabla 1)
    filaActual = filaFinTabla1 + 3;
    console.log('Creando TABLA 2 en fila ' + filaActual + '...');
    const filaFinTabla2 = crearTablaMetricasEjecutivo(prodSheet, listaEjecutivos, estados, filaActual, 1, colRefs);
    console.log('✓ TABLA 2 completada. Última fila: ' + filaFinTabla2);
    
    // TABLA 3 y 4: Clínicas (si existen)
    if (listaClinicas.length > 0 && colRefs.clinica) {
      // TABLA 3: Clínicas por Estado (3 filas después de Tabla 2)
      filaActual = filaFinTabla2 + 3;
      console.log('Creando TABLA 3 en fila ' + filaActual + '...');
      const filaFinTabla3 = crearTablaClinicaPorEstado(prodSheet, listaClinicas, estados, filaActual, 1, colRefs);
      console.log('✓ TABLA 3 completada. Última fila: ' + filaFinTabla3);
      
      // TABLA 4: Métricas por Clínica (3 filas después de Tabla 3)
      filaActual = filaFinTabla3 + 3;
      console.log('Creando TABLA 4 en fila ' + filaActual + '...');
      const filaFinTabla4 = crearTablaMetricasClinica(prodSheet, listaClinicas, filaActual, 1, colRefs);
      console.log('✓ TABLA 4 completada. Última fila: ' + filaFinTabla4);
    } else {
      console.log('⚠️ No se crearon tablas de clínicas (no hay datos de clínicas)');
    }
    
    prodSheet.autoResizeColumns(1, 15);
    console.log('✅ Hoja PRODUCTIVIDAD creada exitosamente');
    
  } catch (error) {
    console.error('❌ Error creando PRODUCTIVIDAD:', error.message);
    console.error(error.stack);
    SpreadsheetApp.getUi().alert('❌ Error', 'Error creando PRODUCTIVIDAD:\n\n' + error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * TABLA 1: Ejecutivos por Estado
 * ⭐ RETORNA la última fila usada
 */
function crearTablaEjecutivoPorEstado(sheet, ejecutivos, estados, filaInicio, colInicio, colRefs) {
  console.log('  → Escribiendo encabezados TABLA 1...');
  sheet.getRange(filaInicio, colInicio).setValue('EJECUTIVO');
  
  estados.forEach((estado, index) => {
    sheet.getRange(filaInicio, colInicio + 1 + index).setValue(estado);
  });
  
  sheet.getRange(filaInicio, colInicio + estados.length + 1).setValue('Suma total');
  
  const rangoEncabezados = sheet.getRange(filaInicio, colInicio, 1, estados.length + 2);
  rangoEncabezados.setBackground('#4472C4');
  rangoEncabezados.setFontColor('white');
  rangoEncabezados.setFontWeight('bold');
  rangoEncabezados.setHorizontalAlignment('center');
  
  console.log('  → Escribiendo ' + ejecutivos.length + ' ejecutivos...');
  ejecutivos.forEach((ejecutivo, index) => {
    const fila = filaInicio + 1 + index;
    const letraEjecutivo = columnNumberToLetter(colInicio);
    
    sheet.getRange(fila, colInicio).setValue(ejecutivo);
    
    estados.forEach((estado, estadoIndex) => {
      const col = colInicio + 1 + estadoIndex;
      sheet.getRange(fila, col).setFormula(
        '=COUNTIFS(BBDD_REPORTE!$' + colRefs.ejecutivo + '$2:$' + colRefs.ejecutivo + '$12000;' + 
        letraEjecutivo + fila + 
        ';BBDD_REPORTE!$' + colRefs.estado + '$2:$' + colRefs.estado + '$12000;"' + estado + '")'
      );
    });
    
    const colSuma = colInicio + estados.length + 1;
    const letraFirstEstado = columnNumberToLetter(colInicio + 1);
    const letraLastEstado = columnNumberToLetter(colInicio + estados.length);
    sheet.getRange(fila, colSuma).setFormula('=SUM(' + letraFirstEstado + fila + ':' + letraLastEstado + fila + ')');
  });
  
  // Fila de totales
  const filaTotales = filaInicio + ejecutivos.length + 1;
  sheet.getRange(filaTotales, colInicio).setValue('Total General');
  
  for (let i = 1; i <= estados.length + 1; i++) {
    const col = colInicio + i;
    const letraCol = columnNumberToLetter(col);
    sheet.getRange(filaTotales, col).setFormula('=SUM(' + letraCol + (filaInicio + 1) + ':' + letraCol + (filaInicio + ejecutivos.length) + ')');
  }
  
  const rangoTotales = sheet.getRange(filaTotales, colInicio, 1, estados.length + 2);
  rangoTotales.setBackground('#4472C4');
  rangoTotales.setFontColor('white');
  rangoTotales.setFontWeight('bold');
  rangoTotales.setHorizontalAlignment('center');
  
  sheet.getRange(filaInicio + 1, colInicio + 1, ejecutivos.length, estados.length + 1).setHorizontalAlignment('center');
  sheet.getRange(filaInicio, colInicio, ejecutivos.length + 2, estados.length + 2).setBorder(true, true, true, true, true, true);
  
  return filaTotales; // ⭐ RETORNAR última fila
}

/**
 * TABLA 2: Métricas por Ejecutivo
 * ⭐ RETORNA la última fila usada
 */
function crearTablaMetricasEjecutivo(sheet, ejecutivos, estados, filaInicio, colInicio, colRefs) {
  console.log('  → TABLA 2: Iniciando creación...');
  console.log('  → Ejecutivos recibidos: ' + ejecutivos.length);
  console.log('  → Fila inicio: ' + filaInicio);
  
  if (!ejecutivos || ejecutivos.length === 0) {
    throw new Error('TABLA 2: Array de ejecutivos vacío o undefined');
  }
  
  const encabezados = ['EJECUTIVO', 'GESTIONADO', 'META', 'AVANCE', 'CONTACTADO', '% CONTACTADO', 'INTERESADO', '% INTERESADO', 'CERRADO', 'RENDIMIENTO'];
  
  // Escribir encabezados
  console.log('  → Escribiendo encabezados TABLA 2...');
  encabezados.forEach((encabezado, index) => {
    sheet.getRange(filaInicio, colInicio + index).setValue(encabezado);
  });
  
  const rangoEncabezados = sheet.getRange(filaInicio, colInicio, 1, encabezados.length);
  rangoEncabezados.setBackground('#4472C4');
  rangoEncabezados.setFontColor('white');
  rangoEncabezados.setFontWeight('bold');
  rangoEncabezados.setHorizontalAlignment('center');
  
  const filaInicioTabla1 = 2;
  
  // Escribir datos de ejecutivos
  console.log('  → Escribiendo datos para ' + ejecutivos.length + ' ejecutivos...');
  ejecutivos.forEach((ejecutivo, index) => {
    const fila = filaInicio + 1 + index;
    const filaTabla1 = filaInicioTabla1 + index;
    const letraEjecutivo = columnNumberToLetter(colInicio);
    
    sheet.getRange(fila, colInicio).setValue(ejecutivo);
    
    // GESTIONADO: Suma de estados (referencia a Tabla 1)
    const formulaGestionados = '=B' + filaTabla1 + '+C' + filaTabla1 + '+D' + filaTabla1 + '+E' + filaTabla1 + '+G' + filaTabla1;
    sheet.getRange(fila, colInicio + 1).setFormula(formulaGestionados);
    
    // META: Total de registros del ejecutivo
    sheet.getRange(fila, colInicio + 2).setFormula('=COUNTIF(BBDD_REPORTE!$' + colRefs.ejecutivo + '$2:$' + colRefs.ejecutivo + '$12000;' + letraEjecutivo + fila + ')');
    
    // AVANCE
    const letraGestionado = columnNumberToLetter(colInicio + 1);
    const letraMeta = columnNumberToLetter(colInicio + 2);
    sheet.getRange(fila, colInicio + 3).setFormula('=IFERROR(' + letraGestionado + fila + '/' + letraMeta + fila + ';0)');
    sheet.getRange(fila, colInicio + 3).setNumberFormat('0%');
    
    // CONTACTADO
    sheet.getRange(fila, colInicio + 4).setFormula('=B' + filaTabla1 + '+C' + filaTabla1 + '+D' + filaTabla1);
    
    // % CONTACTADO
    const letraContactado = columnNumberToLetter(colInicio + 4);
    sheet.getRange(fila, colInicio + 5).setFormula('=IFERROR(' + letraContactado + fila + '/' + letraGestionado + fila + ';0)');
    sheet.getRange(fila, colInicio + 5).setNumberFormat('0%');
    
    // INTERESADO
    sheet.getRange(fila, colInicio + 6).setFormula('=D' + filaTabla1);
    
    // % INTERESADO
    const letraInteresado = columnNumberToLetter(colInicio + 6);
    sheet.getRange(fila, colInicio + 7).setFormula('=IFERROR(' + letraInteresado + fila + '/' + letraGestionado + fila + ';0)');
    sheet.getRange(fila, colInicio + 7).setNumberFormat('0%');
    
    // CERRADO
    sheet.getRange(fila, colInicio + 8).setFormula('=B' + filaTabla1);
    
    // RENDIMIENTO
    const letraCerrado = columnNumberToLetter(colInicio + 8);
    sheet.getRange(fila, colInicio + 9).setFormula('=IFERROR(' + letraCerrado + fila + '/' + letraGestionado + fila + ';0)');
    sheet.getRange(fila, colInicio + 9).setNumberFormat('0%');
  });
  
  // FILA DE TOTALES
  console.log('  → Escribiendo fila de totales...');
  const filaTotal = filaInicio + ejecutivos.length + 1;
  sheet.getRange(filaTotal, colInicio).setValue('Total General');
  
  // Columnas numéricas: GESTIONADO (1), META (2), CONTACTADO (4), INTERESADO (6), CERRADO (8)
  [1, 2, 4, 6, 8].forEach(offset => {
    const col = colInicio + offset;
    const letraCol = columnNumberToLetter(col);
    sheet.getRange(filaTotal, col).setFormula('=SUM(' + letraCol + (filaInicio + 1) + ':' + letraCol + (filaInicio + ejecutivos.length) + ')');
  });
  
  // AVANCE (columna 3): Total Gestionado / Total Meta
  const letraGestionado = columnNumberToLetter(colInicio + 1);
  const letraMeta = columnNumberToLetter(colInicio + 2);
  sheet.getRange(filaTotal, colInicio + 3).setFormula('=IFERROR(' + letraGestionado + filaTotal + '/' + letraMeta + filaTotal + ';0)');
  sheet.getRange(filaTotal, colInicio + 3).setNumberFormat('0%');
  
  // % CONTACTADO (columna 5): Total Contactado / Total Gestionado
  const letraContactado = columnNumberToLetter(colInicio + 4);
  sheet.getRange(filaTotal, colInicio + 5).setFormula('=IFERROR(' + letraContactado + filaTotal + '/' + letraGestionado + filaTotal + ';0)');
  sheet.getRange(filaTotal, colInicio + 5).setNumberFormat('0%');
  
  // % INTERESADO (columna 7): Total Interesado / Total Gestionado
  const letraInteresado = columnNumberToLetter(colInicio + 6);
  sheet.getRange(filaTotal, colInicio + 7).setFormula('=IFERROR(' + letraInteresado + filaTotal + '/' + letraGestionado + filaTotal + ';0)');
  sheet.getRange(filaTotal, colInicio + 7).setNumberFormat('0%');
  
  // RENDIMIENTO (columna 9): Total Cerrado / Total Gestionado
  const letraCerrado = columnNumberToLetter(colInicio + 8);
  sheet.getRange(filaTotal, colInicio + 9).setFormula('=IFERROR(' + letraCerrado + filaTotal + '/' + letraGestionado + filaTotal + ';0)');
  sheet.getRange(filaTotal, colInicio + 9).setNumberFormat('0%');
  
  // Formato final
  const rangoTotales = sheet.getRange(filaTotal, colInicio, 1, encabezados.length);
  rangoTotales.setBackground('#4472C4');
  rangoTotales.setFontColor('white');
  rangoTotales.setFontWeight('bold');
  rangoTotales.setHorizontalAlignment('center');
  
  sheet.getRange(filaInicio + 1, colInicio + 1, ejecutivos.length, encabezados.length - 1).setHorizontalAlignment('center');
  sheet.getRange(filaInicio, colInicio, ejecutivos.length + 2, encabezados.length).setBorder(true, true, true, true, true, true);
  
  console.log('  → TABLA 2 completada exitosamente');
  
  return filaTotal; // ⭐ RETORNAR última fila
}

/**
 * TABLA 3: Clínicas por Estado
 * ⭐ RETORNA la última fila usada
 */
function crearTablaClinicaPorEstado(sheet, clinicas, estados, filaInicio, colInicio, colRefs) {
  if (!colRefs.clinica) return filaInicio;
  
  sheet.getRange(filaInicio, colInicio).setValue('CLINICA');
  
  estados.forEach((estado, index) => {
    sheet.getRange(filaInicio, colInicio + 1 + index).setValue(estado);
  });
  
  sheet.getRange(filaInicio, colInicio + estados.length + 1).setValue('Suma total');
  
  const rangoEncabezados = sheet.getRange(filaInicio, colInicio, 1, estados.length + 2);
  rangoEncabezados.setBackground('#4472C4');
  rangoEncabezados.setFontColor('white');
  rangoEncabezados.setFontWeight('bold');
  rangoEncabezados.setHorizontalAlignment('center');
  
  clinicas.forEach((clinica, index) => {
    const fila = filaInicio + 1 + index;
    const letraClinica = columnNumberToLetter(colInicio);
    
    sheet.getRange(fila, colInicio).setValue(clinica);
    
    estados.forEach((estado, estadoIndex) => {
      const col = colInicio + 1 + estadoIndex;
      sheet.getRange(fila, col).setFormula(
        '=COUNTIFS(BBDD_REPORTE!$' + colRefs.clinica + '$2:$' + colRefs.clinica + '$12000;' + 
        letraClinica + fila + 
        ';BBDD_REPORTE!$' + colRefs.estado + '$2:$' + colRefs.estado + '$12000;"' + estado + '")'
      );
    });
    
    const colSuma = colInicio + estados.length + 1;
    const letraFirstEstado = columnNumberToLetter(colInicio + 1);
    const letraLastEstado = columnNumberToLetter(colInicio + estados.length);
    sheet.getRange(fila, colSuma).setFormula('=SUM(' + letraFirstEstado + fila + ':' + letraLastEstado + fila + ')');
  });
  
  const filaTotales = filaInicio + clinicas.length + 1;
  sheet.getRange(filaTotales, colInicio).setValue('Total General');
  
  for (let i = 1; i <= estados.length + 1; i++) {
    const col = colInicio + i;
    const letraCol = columnNumberToLetter(col);
    sheet.getRange(filaTotales, col).setFormula('=SUM(' + letraCol + (filaInicio + 1) + ':' + letraCol + (filaInicio + clinicas.length) + ')');
  }
  
  const rangoTotales = sheet.getRange(filaTotales, colInicio, 1, estados.length + 2);
  rangoTotales.setBackground('#4472C4');
  rangoTotales.setFontColor('white');
  rangoTotales.setFontWeight('bold');
  rangoTotales.setHorizontalAlignment('center');
  
  sheet.getRange(filaInicio + 1, colInicio + 1, clinicas.length, estados.length + 1).setHorizontalAlignment('center');
  sheet.getRange(filaInicio, colInicio, clinicas.length + 2, estados.length + 2).setBorder(true, true, true, true, true, true);
  
  return filaTotales; // ⭐ RETORNAR última fila
}

/**
 * TABLA 4: Métricas por Clínica
 * ⭐ RETORNA la última fila usada
 */
function crearTablaMetricasClinica(sheet, clinicas, filaInicio, colInicio, colRefs) {
  console.log('  → TABLA 4: Iniciando creación...');
  console.log('  → Clínicas recibidas: ' + clinicas.length);
  
  if (!colRefs.clinica) {
    console.log('  → No hay columna de clínica, saltando TABLA 4');
    return filaInicio;
  }
  
  if (!clinicas || clinicas.length === 0) {
    throw new Error('TABLA 4: Array de clínicas vacío o undefined');
  }
  
  const encabezados = ['CLINICA', 'GESTIONADO', 'META', 'AVANCE', 'CONTACTADO', '% CONTACTADO', 'INTERESADO', '% INTERESADO', 'CERRADO', 'RENDIMIENTO'];
  
  console.log('  → Escribiendo encabezados TABLA 4...');
  encabezados.forEach((encabezado, index) => {
    sheet.getRange(filaInicio, colInicio + index).setValue(encabezado);
  });
  
  const rangoEncabezados = sheet.getRange(filaInicio, colInicio, 1, encabezados.length);
  rangoEncabezados.setBackground('#4472C4');
  rangoEncabezados.setFontColor('white');
  rangoEncabezados.setFontWeight('bold');
  rangoEncabezados.setHorizontalAlignment('center');
  
  console.log('  → Escribiendo datos para ' + clinicas.length + ' clínicas...');
  clinicas.forEach((clinica, index) => {
    const fila = filaInicio + 1 + index;
    const letraClinica = columnNumberToLetter(colInicio);
    
    sheet.getRange(fila, colInicio).setValue(clinica);
    
    // GESTIONADO
    sheet.getRange(fila, colInicio + 1).setFormula(
      '=COUNTIFS(BBDD_REPORTE!$' + colRefs.clinica + '$2:$' + colRefs.clinica + '$12000;' + letraClinica + fila + 
      ';BBDD_REPORTE!$' + colRefs.estado + '$2:$' + colRefs.estado + '$12000;"Cerrado")+' +
      'COUNTIFS(BBDD_REPORTE!$' + colRefs.clinica + '$2:$' + colRefs.clinica + '$12000;' + letraClinica + fila + 
      ';BBDD_REPORTE!$' + colRefs.estado + '$2:$' + colRefs.estado + '$12000;"En Gestión")+' +
      'COUNTIFS(BBDD_REPORTE!$' + colRefs.clinica + '$2:$' + colRefs.clinica + '$12000;' + letraClinica + fila + 
      ';BBDD_REPORTE!$' + colRefs.estado + '$2:$' + colRefs.estado + '$12000;"Interesado")+' +
      'COUNTIFS(BBDD_REPORTE!$' + colRefs.clinica + '$2:$' + colRefs.clinica + '$12000;' + letraClinica + fila + 
      ';BBDD_REPORTE!$' + colRefs.estado + '$2:$' + colRefs.estado + '$12000;"No Contactado")+' +
      'COUNTIFS(BBDD_REPORTE!$' + colRefs.clinica + '$2:$' + colRefs.clinica + '$12000;' + letraClinica + fila + 
      ';BBDD_REPORTE!$' + colRefs.estado + '$2:$' + colRefs.estado + '$12000;"Sin Interés")'
    );
    
    // META
    sheet.getRange(fila, colInicio + 2).setFormula('=COUNTIF(BBDD_REPORTE!$' + colRefs.clinica + '$2:$' + colRefs.clinica + '$12000;' + letraClinica + fila + ')');
    
    // AVANCE
    const letraGestionado = columnNumberToLetter(colInicio + 1);
    const letraMeta = columnNumberToLetter(colInicio + 2);
    sheet.getRange(fila, colInicio + 3).setFormula('=IFERROR(' + letraGestionado + fila + '/' + letraMeta + fila + ';0)');
    sheet.getRange(fila, colInicio + 3).setNumberFormat('0%');
    
    // CONTACTADO
    sheet.getRange(fila, colInicio + 4).setFormula(
      '=COUNTIFS(BBDD_REPORTE!$' + colRefs.clinica + '$2:$' + colRefs.clinica + '$12000;' + letraClinica + fila + 
      ';BBDD_REPORTE!$' + colRefs.estado + '$2:$' + colRefs.estado + '$12000;"Cerrado")+' +
      'COUNTIFS(BBDD_REPORTE!$' + colRefs.clinica + '$2:$' + colRefs.clinica + '$12000;' + letraClinica + fila + 
      ';BBDD_REPORTE!$' + colRefs.estado + '$2:$' + colRefs.estado + '$12000;"En Gestión")+' +
      'COUNTIFS(BBDD_REPORTE!$' + colRefs.clinica + '$2:$' + colRefs.clinica + '$12000;' + letraClinica + fila + 
      ';BBDD_REPORTE!$' + colRefs.estado + '$2:$' + colRefs.estado + '$12000;"Interesado")'
    );
    
    // % CONTACTADO
    const letraContactado = columnNumberToLetter(colInicio + 4);
    sheet.getRange(fila, colInicio + 5).setFormula('=IFERROR(' + letraContactado + fila + '/' + letraGestionado + fila + ';0)');
    sheet.getRange(fila, colInicio + 5).setNumberFormat('0%');
    
    // INTERESADO
    sheet.getRange(fila, colInicio + 6).setFormula('=COUNTIFS(BBDD_REPORTE!$' + colRefs.clinica + '$2:$' + colRefs.clinica + '$12000;' + letraClinica + fila + ';BBDD_REPORTE!$' + colRefs.estado + '$2:$' + colRefs.estado + '$12000;"Interesado")');
    
    // % INTERESADO
    const letraInteresado = columnNumberToLetter(colInicio + 6);
    sheet.getRange(fila, colInicio + 7).setFormula('=IFERROR(' + letraInteresado + fila + '/' + letraGestionado + fila + ';0)');
    sheet.getRange(fila, colInicio + 7).setNumberFormat('0%');
    
    // CERRADO
    sheet.getRange(fila, colInicio + 8).setFormula('=COUNTIFS(BBDD_REPORTE!$' + colRefs.clinica + '$2:$' + colRefs.clinica + '$12000;' + letraClinica + fila + ';BBDD_REPORTE!$' + colRefs.estado + '$2:$' + colRefs.estado + '$12000;"Cerrado")');
    
    // RENDIMIENTO
    const letraCerrado = columnNumberToLetter(colInicio + 8);
    sheet.getRange(fila, colInicio + 9).setFormula('=IFERROR(' + letraCerrado + fila + '/' + letraGestionado + fila + ';0)');
    sheet.getRange(fila, colInicio + 9).setNumberFormat('0%');
  });
  
  // FILA DE TOTALES
  console.log('  → Escribiendo fila de totales...');
  const filaTotal = filaInicio + clinicas.length + 1;
  sheet.getRange(filaTotal, colInicio).setValue('Total General');
  
  // Columnas numéricas
  [1, 2, 4, 6, 8].forEach(offset => {
    const col = colInicio + offset;
    const letraCol = columnNumberToLetter(col);
    sheet.getRange(filaTotal, col).setFormula('=SUM(' + letraCol + (filaInicio + 1) + ':' + letraCol + (filaInicio + clinicas.length) + ')');
  });
  
  // Porcentajes
  const letraGestionado = columnNumberToLetter(colInicio + 1);
  const letraMeta = columnNumberToLetter(colInicio + 2);
  sheet.getRange(filaTotal, colInicio + 3).setFormula('=IFERROR(' + letraGestionado + filaTotal + '/' + letraMeta + filaTotal + ';0)');
  sheet.getRange(filaTotal, colInicio + 3).setNumberFormat('0%');
  
  const letraContactado = columnNumberToLetter(colInicio + 4);
  sheet.getRange(filaTotal, colInicio + 5).setFormula('=IFERROR(' + letraContactado + filaTotal + '/' + letraGestionado + filaTotal + ';0)');
  sheet.getRange(filaTotal, colInicio + 5).setNumberFormat('0%');
  
  const letraInteresado = columnNumberToLetter(colInicio + 6);
  sheet.getRange(filaTotal, colInicio + 7).setFormula('=IFERROR(' + letraInteresado + filaTotal + '/' + letraGestionado + filaTotal + ';0)');
  sheet.getRange(filaTotal, colInicio + 7).setNumberFormat('0%');
  
  const letraCerrado = columnNumberToLetter(colInicio + 8);
  sheet.getRange(filaTotal, colInicio + 9).setFormula('=IFERROR(' + letraCerrado + filaTotal + '/' + letraGestionado + filaTotal + ';0)');
  sheet.getRange(filaTotal, colInicio + 9).setNumberFormat('0%');
  
  // Formato
  const rangoTotales = sheet.getRange(filaTotal, colInicio, 1, encabezados.length);
  rangoTotales.setBackground('#4472C4');
  rangoTotales.setFontColor('white');
  rangoTotales.setFontWeight('bold');
  rangoTotales.setHorizontalAlignment('center');
  
  sheet.getRange(filaInicio + 1, colInicio + 1, clinicas.length, encabezados.length - 1).setHorizontalAlignment('center');
  sheet.getRange(filaInicio, colInicio, clinicas.length + 2, encabezados.length).setBorder(true, true, true, true, true, true);
  
  console.log('  → TABLA 4 completada exitosamente');
  
  return filaTotal; // ⭐ RETORNAR última fila
}

/**
 * Convierte número de columna a letra
 */
function columnNumberToLetter(columnNumber) {
  let letter = '';
  while (columnNumber > 0) {
    const remainder = (columnNumber - 1) % 26;
    letter = String.fromCharCode(65 + remainder) + letter;
    columnNumber = Math.floor((columnNumber - 1) / 26);
  }
  return letter;
}