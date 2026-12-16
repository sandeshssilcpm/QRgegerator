// UpdateBooking - admin: writes section D of the form (vehicle, drivers, approval, status, KM, remarks) to the record in fm_UpdateRef.
function main(workbook: ExcelScript.Workbook): string {
  const PWD = "GWT@2026";
  const val = (n: string) => workbook.getNamedItem(n).getRange().getValue();
  const msg = (m: string) => workbook.getNamedItem("fm_Msg").getRange().setValue(m);
  const ref = String(val("fm_UpdateRef")).trim();
  const table = workbook.getTable("tblBookings");
  const refs = table.getColumnByName("Booking Ref").getRangeBetweenHeaderAndTotal().getValues().map(r => r[0]);
  const i = refs.indexOf(ref);
  if (i < 0) { msg("Reference not found: " + ref); return "not found"; }
  const rec = workbook.getWorksheet("Booking Records");
  rec.getProtection().unprotect(PWD);
  const set = (col: string, name: string, keepBlank = true) => {
    const v = val(name);
    if (keepBlank && (v === "" || v === null)) return;
    table.getColumnByName(col).getRangeBetweenHeaderAndTotal().getCell(i, 0).setValue(v as string | number);
  };
  set("Assigned Vehicle", "fm_Veh"); set("Driver 1", "fm_Driver1"); set("Driver 2", "fm_Driver2");
  set("Approval Status", "fm_Appr"); set("Approved By", "fm_ApprBy"); set("Approval Date", "fm_ApprDate");
  set("Booking Status", "fm_Status"); set("Remarks", "fm_Remarks"); set("Trip KM", "fm_KM");
  rec.getProtection().protect({ allowAutoFilter: true, allowFormatColumns: true }, PWD);
  const chk = table.getColumnByName("Data Check").getRangeBetweenHeaderAndTotal().getCell(i, 0).getValue();
  msg(`Updated ${ref}. Data Check: ${chk}`);
  return String(chk);
}
