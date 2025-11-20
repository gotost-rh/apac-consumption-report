function onOpen() 
{
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('Weekly Consumption Report')
      //.addItem('Update PSA Data','updateTimecards')
      .addItem('Create Report', 'createReport')
      .addItem('Export Report (PDF)', 'exportReport')
      .addItem('Reset Report', 'resetReport')
      .addToUi();
}