// ClearSampleData - run ONCE before go-live. Deletes all sample bookings and leaves one blank template row.
function main(workbook: ExcelScript.Workbook) {
  const PWD = "GWT@2026";
  const sh = workbook.getWorksheet("Booking Records");
  const t = workbook.getTable("tblBookings");
  sh.getProtection().unprotect(PWD);
  const n = t.getRowCount();
  if (n > 1) t.deleteRowsAt(1, n - 1);
  t.getRangeBetweenHeaderAndTotal().getResizedRange(0, -14).clear(ExcelScript.ClearApplyTo.contents);
  sh.getProtection().protect({ allowAutoFilter: true, allowFormatColumns: true }, PWD);
}
