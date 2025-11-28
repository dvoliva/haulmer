function onOpen() {
  var ui = SpreadsheetApp.getUi(); // Or DocumentApp, SlidesApp, or FormApp.
  ui.createMenu('Haulmer')
      .addItem('Completar Planilla', 'processData')
      .addItem('Incidencias Por Ticket', 'averageTime')
      .addItem('Desempeño Por Agente', 'averageAgentTime')
      .addItem('Limpiar', 'cleanUpSheet')
      .addToUi();
}

