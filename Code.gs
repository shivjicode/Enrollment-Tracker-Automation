
function onEdit(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  if (sheet.getName() !== "Lead_Entry") return;

  const firstCol = e.range.getColumn();
  const lastCol = e.range.getLastColumn();

  if (lastCol < 3 || firstCol > 19) return;

  const lock = LockService.getDocumentLock();
  if (!lock || !lock.tryLock(10000)) return;

  try {
    const props = PropertiesService.getDocumentProperties();
    let counter = Number(props.getProperty("NEXT_LEAD_ID") || 1);

    const startRow = Math.max(2, e.range.getRow());
    const endRow = Math.min(1000, e.range.getLastRow());

    for (let row = startRow; row <= endRow; row++) {
      const values = sheet.getRange(row, 3, 1, 17).getValues()[0];
      if (!values.some(value => value !== "")) continue;

      const timestampCell = sheet.getRange(row, 1);
      const idCell = sheet.getRange(row, 2);

      if (timestampCell.isBlank()) {
        timestampCell.setValue(new Date());
        timestampCell.setNumberFormat("dd-mmm-yyyy hh:mm:ss");
      }

      if (idCell.isBlank()) {
        idCell.setValue("WSC-" + String(counter).padStart(5, "0"));
        counter++;
      }
    }

    props.setProperty("NEXT_LEAD_ID", String(counter));
  } finally {
    lock.releaseLock();
  }
}
