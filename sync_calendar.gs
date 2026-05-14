/**
 * @file sync_calendar.gs
 * Google Apps Script para sincronizar turnos de Google Sheets a Google Calendar de forma dinámica.
 * Genera un calendario INDIVIDUAL por cada empleado.
 */

const MONTH_NAMES = [
  "ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", 
  "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"
];

/**
 * Función que se ejecuta al abrir la hoja de cálculo.
 * Crea un menú personalizado para poder forzar la sincronización en cualquier momento.
 */
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('Sincronizar Turnos')
      .addItem('Actualizar desde Excel y Sincronizar', 'updateFromExcel')
      .addItem('Solo Sincronizar Calendarios', 'syncCalendar')
      .addToUi();
}

/**
 * Función principal que lee todos los turnos y los sincroniza.
 */
function syncCalendar() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const data = sheet.getDataRange().getValues();
  
  // Extraer año de la primera celda (ej: "CALENDARIO 2026")
  let currentYear = new Date().getFullYear();
  let firstCell = String(data[0][0]);
  let yearMatch = firstCell.match(/20\d{2}/);
  if (yearMatch) {
    currentYear = parseInt(yearMatch[0], 10);
  }

  let currentMonthIndex = -1;
  let dayColumns = {}; 
  
  // Lista de todos los turnos encontrados: array de objetos { employee, date, shift }
  let allShifts = [];
  let employeesSet = {}; // Para guardar los nombres de empleados encontrados

  // PASO 1: Recopilar todos los turnos del documento
  for (let r = 0; r < data.length; r++) {
    let row = data[r];
    let col0 = String(row[0]).trim().toUpperCase();

    if (MONTH_NAMES.indexOf(col0) !== -1) {
      currentMonthIndex = MONTH_NAMES.indexOf(col0);
      dayColumns = {};
      for (let c = 1; c < row.length; c++) {
        let val = parseInt(row[c], 10);
        if (!isNaN(val) && val >= 1 && val <= 31) {
          dayColumns[c] = val;
        }
      }
    } else if (
      currentMonthIndex !== -1 && 
      col0 !== "" && 
      !col0.includes("HORAS") && 
      !col0.includes("FESTIVO") && 
      !col0.includes("JORNADA") &&
      !col0.includes("MEDIA") &&
      col0.length > 2
    ) {
      let employeeName = col0;
      employeesSet[employeeName] = true;
      
      for (let c = 1; c < row.length; c++) {
        if (dayColumns[c]) {
          let day = dayColumns[c];
          let shift = String(row[c]).trim().toUpperCase();
          
          if (shift && shift !== 'F' && shift !== 'V' && shift !== 'B') {
            let date = new Date(currentYear, currentMonthIndex, day);
            allShifts.push({
              employee: employeeName,
              date: date,
              shift: shift,
              day: day,
              monthIndex: currentMonthIndex
            });
          }
        }
      }
    }
  }

  let employeesList = Object.keys(employeesSet).filter(name => name === 'DAYHER');
  if (employeesList.length === 0) {
    SpreadsheetApp.getActiveSpreadsheet().toast('No se encontró el empleado DAYHER en la hoja.', 'Aviso');
    return;
  }

  // Límites para buscar eventos
  const startTime = new Date(currentYear, 0, 1);
  const endTime = new Date(currentYear + 1, 0, 1);

  // PASO 2: Sincronizar calendario por calendario (un calendario por empleado)
  for (let e = 0; e < employeesList.length; e++) {
    let employeeName = employeesList[e];
    let calendarName = "Turnos - " + employeeName;
    
    // Obtener o crear el calendario del empleado
    let calendars = CalendarApp.getCalendarsByName(calendarName);
    let calendar;
    if (calendars.length > 0) {
      calendar = calendars[0];
    } else {
      calendar = CalendarApp.createCalendar(calendarName, {
        summary: 'Turnos de ' + employeeName
      });
    }

    // Obtener eventos existentes del empleado para este año
    const existingEvents = calendar.getEvents(startTime, endTime);
    let existingEventsMap = {};
    existingEvents.forEach(event => {
      let dateStr = Utilities.formatDate(event.getStartTime(), Session.getScriptTimeZone(), "yyyy-MM-dd");
      existingEventsMap[dateStr] = event;
    });

    // Filtrar los turnos de este empleado
    let employeeShifts = allShifts.filter(s => s.employee === employeeName);
    let validDatesFound = {}; // "yyyy-MM-dd" -> true

    // Crear / Actualizar eventos
    for (let i = 0; i < employeeShifts.length; i++) {
      let shiftData = employeeShifts[i];
      let shift = shiftData.shift;
      let date = shiftData.date;
      
      let dateStr = Utilities.formatDate(date, Session.getScriptTimeZone(), "yyyy-MM-dd");
      validDatesFound[dateStr] = true;

      let eventTitle = "Turno: " + shift;
      if (shift === 'T') {
        eventTitle = "Tarde Hotel";
      } else if (shift === 'M') {
        eventTitle = "Mañana Hotel";
      } else if (shift === 'MR') {
        eventTitle = "Media M Hotel";
      } else if (shift === 'TR') {
        eventTitle = "Media T Hotel";
      }

      let startHour = 0, startMin = 0, endHour = 0, endMin = 0;
      let isAllDay = false;
      let endDaysOffset = 0;

      // Determinar horas según la lógica de turnos
      if (shift.startsWith('M') && shift !== 'MR' && !shift.includes('MR/')) {
        startHour = 7; endHour = 15;
      } else if (shift.startsWith('T') && shift !== 'TR' && !shift.includes('TR/')) {
        startHour = 15; endHour = 0; endDaysOffset = 1; // Termina a medianoche
      } else if (shift === 'MR' || shift.startsWith('MR/')) {
        if (date.getDay() === 0) { // Domingo
          startHour = 10; endHour = 15;
        } else {
          startHour = 7; endHour = 12;
        }
      } else if (shift === 'TR' || shift.startsWith('TR/')) {
        startHour = 18; endHour = 23;
      } else {
        isAllDay = true;
      }

      let existingEvent = existingEventsMap[dateStr];
      let description = "Empleado: " + employeeName + "\nTurno: " + shift + "\n\nActualizado dinámicamente.";

      if (!existingEvent) {
        // Crear nuevo evento
        try {
          if (isAllDay) {
            calendar.createAllDayEvent(eventTitle, date, {description: description});
          } else {
            let dStart = new Date(currentYear, shiftData.monthIndex, shiftData.day, startHour, startMin);
            let dEnd = new Date(currentYear, shiftData.monthIndex, shiftData.day + endDaysOffset, endHour, endMin);
            calendar.createEvent(eventTitle, dStart, dEnd, {description: description});
          }
        } catch(err) {
          Logger.log("Error creando evento para " + employeeName + " en " + dateStr + ": " + err);
        }
      } else {
        // Si existe, verificamos si hay que actualizar el título (si cambiaron el turno)
        if (existingEvent.getTitle() !== eventTitle) {
          existingEvent.deleteEvent();
          try {
            if (isAllDay) {
              calendar.createAllDayEvent(eventTitle, date, {description: description});
            } else {
              let dStart = new Date(currentYear, shiftData.monthIndex, shiftData.day, startHour, startMin);
              let dEnd = new Date(currentYear, shiftData.monthIndex, shiftData.day + endDaysOffset, endHour, endMin);
              calendar.createEvent(eventTitle, dStart, dEnd, {description: description});
            }
          } catch(err) {}
        }
      }
    }

    // Borrar eventos en el calendario de este empleado que ya no existen en la hoja
    for (let dateStr in existingEventsMap) {
      if (!validDatesFound[dateStr]) {
        try {
          existingEventsMap[dateStr].deleteEvent();
        } catch(err) {}
      }
    }
  }

  SpreadsheetApp.getActiveSpreadsheet().toast('Sincronización de calendarios completada.', 'Éxito');
}

/**
 * Función que se ejecuta automáticamente cada vez que se edita una celda.
 */
function onEdit(e) {
  syncCalendar();
}

/**
 * Función que copia el .xlsx original, lo convierte temporalmente a Google Sheets,
 * extrae los datos, actualiza la hoja actual y elimina la copia temporal.
 * IMPORTANTE: Requiere habilitar el servicio avanzado "Drive API" en Apps Script.
 */
function updateFromExcel() {
  // === REEMPLAZA ESTO CON EL ID DE TU ARCHIVO EXCEL ORIGINAL ===
  const excelFileId = '1xqwDMh5_AoAEnKnDPAVm5JS8gLerbqht'; 
  
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast('Descargando datos del Excel original...', 'Actualizando');
    
    // Obtenemos el archivo original de Excel
    const excelFile = DriveApp.getFileById(excelFileId);
    
    // Configuramos la conversión a Google Sheets
    const resource = {
      title: excelFile.getName() + " (Temp_Conversion)",
      mimeType: MimeType.GOOGLE_SHEETS
    };
    
    // Hacemos la copia y conversión usando Drive API (Servicio Avanzado)
    const tempFile = Drive.Files.copy(resource, excelFileId);
    
    // Abrimos el archivo temporal convertido
    const tempSpreadsheet = SpreadsheetApp.openById(tempFile.id);
    const tempSheet = tempSpreadsheet.getSheets()[0]; // Suponiendo que los datos están en la 1ra pestaña
    
    const currentSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const currentSheet = currentSpreadsheet.getActiveSheet();
    
    // Copiamos la pestaña temporal al spreadsheet actual para poder transferir el formato
    const bridgeSheet = tempSheet.copyTo(currentSpreadsheet);
    
    // Limpiamos todo el contenido Y FORMATO de la hoja actual
    currentSheet.clear(); 
    
    // Copiamos datos y formato exacto desde la pestaña puente a la nuestra
    const sourceRange = bridgeSheet.getDataRange();
    if (sourceRange.getNumRows() > 0 && sourceRange.getNumColumns() > 0) {
      sourceRange.copyTo(currentSheet.getRange(1, 1));
      
      // Ajustamos el ancho de las columnas y filas inmovilizadas para que quede idéntico
      for (let i = 1; i <= sourceRange.getNumColumns(); i++) {
        currentSheet.setColumnWidth(i, bridgeSheet.getColumnWidth(i));
      }
      currentSheet.setFrozenRows(bridgeSheet.getFrozenRows());
      currentSheet.setFrozenColumns(bridgeSheet.getFrozenColumns());
    }
    
    // Borramos la pestaña puente (ya no se necesita)
    currentSpreadsheet.deleteSheet(bridgeSheet);
    
    // Borramos el archivo temporal
    DriveApp.getFileById(tempFile.id).setTrashed(true);
    
    SpreadsheetApp.getActiveSpreadsheet().toast('Datos actualizados. Sincronizando calendarios...', 'Éxito');
    
    // Ejecutar sincronización automáticamente después de actualizar
    syncCalendar();
    
  } catch (error) {
    Logger.log("Error al actualizar desde Excel: " + error.toString());
    SpreadsheetApp.getActiveSpreadsheet().toast('Hubo un error al actualizar desde el Excel original. Verifica el ID y los permisos.', 'Error');
  }
}
