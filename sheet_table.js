function onEdit(e) {
  const sheet = e.range.getSheet();
  const row = e.range.getRow();
  const col = e.range.getColumn();

  const colA = 1; // Cột A - trigger
  const colC = 3; // Cột C - priority auto = Medium
  const colE = 5; // Cột E - trạng thái
  const colF = 6; // Cột F - timestamp

  if (col === colA && row > 1) {
    const cellC = sheet.getRange(row, colC);
    const cellE = sheet.getRange(row, colE);
    const cellF = sheet.getRange(row, colF);

    try {
      if (e.value) {
        // Nếu có giá trị ở ô A → set C, E, F
        cellC.setValue("Medium");
        cellE.setValue("Not started");
        cellF.setValue(new Date());
      } else {
        cellC.clearContent();
        cellE.clearContent();
        cellF.clearContent();
      }
    } catch (err) {
      Logger.log("onEdit error: " + err);
    }
  }
}
