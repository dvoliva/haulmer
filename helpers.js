function addColumn(sheet, title) {
  
  var lastColumn = sheet.getLastColumn() // Obtener el ultimo rango(columna) con datos

  sheet.insertColumnAfter(lastColumn) // insertar una columna al final
  
  var cell = sheet.getRange(1, lastColumn + 1) // rango donde va el titulo

  cell // escribir y centrar el titulo
    .setValue(title)
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle")
}

function cleanUpSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var source = ss.getSheetByName("Source");
  var analysis = ss.getSheetByName("Analysis");

  // Limpiar completamente la hoja analysis
  analysis.clear(); 
  analysis.clearConditionalFormatRules(); 

  // Rango completo de datos y formato en source
  var sourceRange = source.getDataRange();

  // Copiar TODO (valores + formato) a analysis
  sourceRange.copyTo(analysis.getRange(1, 1), {
    contentsOnly: false
  });
}

function sortByCount(dic) {

  // Convertir el diccionario en un array de pares [key, value]
  var entries = Object.entries(dic);

  // Ordenar por count
  entries.sort(function(a, b) {
    return b[1].count - a[1].count;  // mayor a menor
  });

  // Reconstruir el diccionario ordenado (opcional)
  var sortedDic = {};
  for (var i = 0; i < entries.length; i++) {
    sortedDic[entries[i][0]] = entries[i][1];
  }

  return sortedDic;
}

function writeKPI(dic) {

  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // limpiar la hoja
  var kpi = ss.getSheetByName("Incidencias Por Ticket");
  if (!kpi) {
    kpi = ss.insertSheet("Incidencias Por Ticket");
  } else {
    kpi.clear();
  }

  // salida
  var output = [];
  output.push(["Tipificado", "Cantidad", "Horas Promedio"]); // encabezados

  //se usa el orden de salida del diccionario
  for (var key in dic) {
    if (dic.hasOwnProperty(key)) {
      output.push([
        key,
        dic[key].count,
        dic[key].avg
      ]);
    }
  }

  // Escribir la tabla completa
  kpi.getRange(1, 1, output.length, 3).setValues(output);

  // config del formato

  // Encabezado
  var header = kpi.getRange(1, 1, 1, 3);
  header.setFontWeight("bold")
        .setFontFamily("Helvetica Neue")
        .setFontSize(8)
        .setBackground("#b0b3b2")
        .setHorizontalAlignment("center");

  kpi.getRange(2, 1, output.length - 1, 3)
    .setFontFamily("Helvetica Neue")
    .setFontSize(8);

  // Ajuste de ancho
  kpi.setColumnWidth(1, 260);
  kpi.setColumnWidth(2, 120);
  kpi.setColumnWidth(3, 150);

  // Centrar cantidad y promedio
  kpi.getRange(2, 2, output.length - 1, 2)
     .setHorizontalAlignment("center");

  // Promedios con dos decimales
  kpi.getRange(2, 3, output.length - 1, 1)
     .setNumberFormat("0.00");

  // Bordes de tabla
  kpi.getRange(1, 1, output.length, 3).setBorder(
    true, true, true, true, true, true
  );

  // Congelar encabezado
  kpi.setFrozenRows(1);
}

function generateReport(dic) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // limpiar hoja report
  var report = ss.getSheetByName("Desempeño Por Agente");
  if (!report) report = ss.insertSheet("Desempeño Por Agente");
  report.clear({ contentsOnly: true });

  // convertir diccionario a array
  var rows = [];
  for (var agent in dic) {
    rows.push([
      agent,
      dic[agent].count,
      dic[agent].total_time,
      dic[agent].avg,
      dic[agent].sla,
      dic[agent].sla_ratio
    ]);
  }

  // Ordenar por AVG ascendente
  rows.sort(function(a, b) {
    return b[5] - a[5];
  });

  // Encabezados
  var headers = [
    "Agente",
    "Cantidad de Casos",
    "Tiempo Total",
    "Promedio (AVG)",
    "SLA Cumplidos",
    "SLA Ratio"
  ];

  report.getRange(1, 1, 1, headers.length)
         .setValues([headers])
         .setFontWeight("bold")
         .setFontFamily("Helvetica Neue")
         .setFontSize(8)
         .setBackground("#b0b3b2")
         .setHorizontalAlignment("center");

  // Datos
  report.getRange(2, 1, rows.length, headers.length)
       .setValues(rows)
       .setFontFamily("Helvetica Neue")
       .setFontSize(8);

  // Formatos base
  report.setFrozenRows(1);
  report.autoResizeColumns(1, headers.length);

  // Formato numérico
  report.getRange(2, 4, rows.length).setNumberFormat("0.00");  // avg
  report.getRange(2, 6, rows.length).setNumberFormat("0.00%"); // ratio
}

function writeResults(sheet, rowIndex, colLetter, result){ //escribe los resultados de SLA en una nueva columna
  var rowNumber = rowIndex + 1
  var cell = sheet.getRange(`${colLetter}${rowNumber}`)

  cell.setValue(result)
  
  cell.setFontFamily("Helvetica Neue");
  cell.setFontSize(8);
  cell.setHorizontalAlignment("center");
  cell.setNumberFormat("0.00");
}

function letterToColumn(letter) {
  var column = 0;
  for (var i = 0; i < letter.length; i++) {
    column = column * 26 + (letter.charCodeAt(i) - 64);
  }
  return column;
}
