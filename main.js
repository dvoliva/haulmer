const POR_GESTIONAR = 'I'
const GESTIONANDO = 'K'
const ESCALADO = 'M'
const FALTA_INFORMACION = 'O'
const PARA_COMUNICAR = 'Q'
const ESPERANDO_CONFIRMACION = 'S'
const RESUELTO = 'U'
const SLA = 'V'
const MILISEGUNDOS_HORA = 3600000

function processData() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var data = sheet.getDataRange().getValues();
  var numRows = data.length - 1; // excluye encabezado

  addColumn(sheet, "SLA");

  // columnas donde se escribirá (convertidas de letra a índice)
  var targetCols = [
    POR_GESTIONAR,
    GESTIONANDO,
    ESCALADO,
    FALTA_INFORMACION,
    PARA_COMUNICAR,
    ESPERANDO_CONFIRMACION,
    RESUELTO,
    SLA
  ].map(letterToColumn);

  var output = targetCols.map(function() {
    return new Array(numRows).fill("");
  });

  var hoy = Date.now();

  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var r = i - 1;

    output[0][r] = (row[9] - row[7]) / MILISEGUNDOS_HORA;
    output[1][r] = (row[11] - row[9]) / MILISEGUNDOS_HORA;
    output[2][r] = (row[13] - row[11]) / MILISEGUNDOS_HORA;
    output[3][r] = (row[15] - row[13]) / MILISEGUNDOS_HORA;
    output[4][r] = (row[17] - row[15]) / MILISEGUNDOS_HORA;
    output[5][r] = (row[19] - row[17]) / MILISEGUNDOS_HORA;
    output[6][r] = (hoy - row[19]) / MILISEGUNDOS_HORA;
    output[7][r] = responseAndResolved(row);
  }

  // escribir todas las columnas en un solo paso
  for (var c = 0; c < targetCols.length; c++) {
    var colIndex = targetCols[c];
    sheet.getRange(2, colIndex, numRows).setValues(output[c].map(function(v){ return [v]; }));
  }

  // aplicar formato solo 1 vez por columna
  for (var c = 0; c < targetCols.length; c++) {
    var colIndex = targetCols[c];
    sheet.getRange(2, colIndex, numRows)
      .setFontFamily("Helvetica Neue")
      .setFontSize(8)
      .setHorizontalAlignment("center")
      .setNumberFormat("0.00");
  }
}

function firstResponseSla(value){
  return parseFloat(value) <= 1
}

function resolvedSla(value){
  return parseFloat(value) <= 18
}

function responseAndResolved(row){
  if(firstResponseSla(row[3])&& resolvedSla(row[4])){
    return true
  } else {
    return false
  }
}

function countType() {
  var data = SpreadsheetApp.getActiveSheet().getRange('F1:F501').getValues()
  var dic = {}
  for (let i = 1;i<data.length;i++){
    if(dic[data[i][0]]){ 

      dic[data[i][0]]['count'] += 1
    } else {
      dic[data[i][0]] = {'count': 1}
    }
  }
  return dic
}

function averageTime(){ // devuelve el tiempo total por tipificado

  var data = SpreadsheetApp.getActiveSheet().getRange('E1:F501').getValues();
  var dic = countType();  // dic = { tipo: {count: X}, ... }

  for (var i = 1; i < data.length; i++) {

    var time = parseFloat(data[i][0]);   // columna E
    var type = data[i][1];                 // columna F

    if (!type || isNaN(time)) continue;  // seguridad

    // Si ya existe avg, suma
    if (dic[type].avg) {
      dic[type].avg += time/dic[type]['count'];

    // Si no existe, CREA avg pero SIN borrar count
    } else {
      dic[type].avg = time/dic[type]['count'];  
    }
  }
  dic = sortByCount(dic)
  console.log(dic);
  writeKPI(dic);

}

function averageAgentTime(){ // devuelve el time total por tipificado
  var data = SpreadsheetApp.getActiveSheet().getRange('E1:V501').getValues()
  var dic = {}
  for (let i = 1;i<data.length;i++){
    var time = parseFloat(data[i][0])
    var agent = data[i][2]
    var sla = data[i][data[i].length-1] ? 1:0

    if (!agent || isNaN(time)) continue;  // seguridad

    if(dic[agent]){
      dic[agent].count += 1
      dic[agent].total_time += time
      dic[agent].avg = dic[agent].total_time/dic[agent].count
      dic[agent].sla += sla
      dic[agent].sla_ratio = dic[agent].sla/dic[agent].count

    } else {
      dic[agent] = {'count': 1, 'total_time' : time, 'avg' : time, 'sla' : sla, 'sla_ratio': 0 }
    }
  }

  generateReport(dic)
}
