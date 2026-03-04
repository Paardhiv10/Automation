function updateMonthlyValue() {
  // Get the sheet
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Investments");

  // Get required cells
  var valueCell = sheet.getRange("C3"); // Total PF amount
  var dateCell = sheet.getRange("D3");  // Last updated date
  var incrementCell = sheet.getRange("F2"); // Monthly PF contribution

  var increment = incrementCell.getValue(); // Read monthly amount dynamically
  var now = new Date();
  var lastUpdated = dateCell.getValue();

  // If no valid date exists, initialize and exit
  if (!(lastUpdated instanceof Date)) {
    dateCell.setValue(new Date(now.getFullYear(), now.getMonth(), 1));
    return;
  }

  // Calculate how many full months have passed
  var monthsDiff = (now.getFullYear() - lastUpdated.getFullYear()) * 12 +
                   (now.getMonth() - lastUpdated.getMonth());

  // If one or more months have passed, update value
  if (monthsDiff > 0) {
    var newValue = valueCell.getValue() + (increment * monthsDiff);
    valueCell.setValue(newValue);

    // Update date to first day of current month
    dateCell.setValue(new Date(now.getFullYear(), now.getMonth(), 1));
  }
}