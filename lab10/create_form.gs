/**
 * ICT6001, Lab 10, Task 4, variant 1: survey on digital habits of students.
 * Run setup() once at script.google.com. It creates the form, the linked table,
 * a summary sheet with a chart, and an e-mail notification for every new response.
 */
function setup() {
  const form = FormApp.create('Digital habits of students');
  form.setDescription('Anonymous study survey, course ICT6001. It takes 2 minutes. No names or e-mails are collected.');

  form.addMultipleChoiceItem().setTitle('What year are you in?')
    .setChoiceValues(['1', '2', '3', '4']).setRequired(true);

  const hours = form.addTextItem().setTitle('How many hours a day do you spend on your phone?').setRequired(true);
  hours.setValidation(FormApp.createTextValidation()
    .setHelpText('Enter a number from 0 to 24').requireNumberBetween(0, 24).build());

  form.addScaleItem().setTitle('How hard is it for you to spend a day without your phone?')
    .setBounds(1, 5).setLabels('Very easy', 'Very hard').setRequired(true);

  form.addListItem().setTitle('What do you use your phone for most?')
    .setChoiceValues(['Social networks', 'Study', 'Video', 'Games', 'Messaging']).setRequired(true);

  form.addCheckboxItem().setTitle('Which devices do you use every day?')
    .setChoiceValues(['Smartphone', 'Laptop', 'Tablet', 'Smart watch', 'Desktop computer']);

  form.addMultipleChoiceItem().setTitle('Do you use your phone in the hour before sleep?')
    .setChoiceValues(['Every day', 'Sometimes', 'Never']).setRequired(true);

  form.addParagraphTextItem().setTitle('Which digital habit would you like to change?');

  const ss = SpreadsheetApp.create('Digital habits: responses');
  ss.setSpreadsheetLocale('en_US');
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  SpreadsheetApp.flush();
  Utilities.sleep(3000);

  // Columns of the response sheet: A time, B year, C hours, D scale, E purpose, F devices, G sleep, H habit
  const fresh = SpreadsheetApp.openById(ss.getId());
  const src = fresh.getSheets().filter(function (s) { return s.getFormUrl(); })[0];
  if (!src) throw new Error('The response sheet did not appear.');
  const ref = "'" + src.getName().replace(/'/g, "''") + "'!";

  const sum = fresh.insertSheet('Summary');
  sum.getRange('A1:B1').setValues([['Difficulty without a phone (1-5)', 'Responses']]).setFontWeight('bold');
  for (let i = 1; i <= 5; i++) {
    sum.getRange(i + 1, 1).setValue(i);
    sum.getRange(i + 1, 2).setFormula('=COUNTIF(' + ref + 'D:D,A' + (i + 1) + ')');
  }
  sum.getRange('A8').setValue('Total responses');
  sum.getRange('B8').setFormula('=COUNT(' + ref + 'D2:D)');
  sum.getRange('A9').setValue('Average hours a day');
  sum.getRange('B9').setFormula('=IFERROR(AVERAGE(' + ref + 'C2:C),0)');
  sum.setColumnWidth(1, 230);

  sum.insertChart(sum.newChart().setChartType(Charts.ChartType.COLUMN)
    .addRange(sum.getRange('A1:B6')).setNumHeaders(1)
    .setPosition(1, 4, 0, 0)
    .setOption('useFirstColumnAsDomain', true)
    .setOption('title', 'How hard is a day without a phone?')
    .setOption('hAxis', { title: '1 = very easy, 5 = very hard' })
    .setOption('vAxis', { title: 'Responses', minValue: 0 })
    .setOption('legend', { position: 'none' }).build());

  ScriptApp.newTrigger('notify').forForm(form).onFormSubmit().create();

  Logger.log('SEND THIS LINK TO CLASSMATES: ' + form.getPublishedUrl());
  Logger.log('Edit the form: ' + form.getEditUrl());
  Logger.log('Table and chart: ' + fresh.getUrl());
}

function notify(e) {
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
    'New response: digital habits survey',
    'Total responses now: ' + e.source.getResponses().length);
}
