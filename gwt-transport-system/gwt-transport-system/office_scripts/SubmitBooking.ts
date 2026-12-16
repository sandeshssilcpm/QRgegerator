// SubmitBooking - appends the form to tblBookings (never overwrites), generates a unique reference.
function main(workbook: ExcelScript.Workbook): string {
  const PWD = "GWT@2026";
  const INPUT_COLS = 29;
  const val = (n: string) => workbook.getNamedItem(n).getRange().getValue();
  const setMsg = (m: string) => workbook.getNamedItem("fm_Msg").getRange().setValue(m);

  const check = String(val("fm_Check"));
  if (!check.startsWith("✔")) { setMsg("Not submitted. " + check); return check; }

  const rec = workbook.getWorksheet("Booking Records");
  const table = workbook.getTable("tblBookings");
  const form = workbook.getWorksheet("Booking Form");
  const prefix = String(workbook.getNamedItem("pPrefix").getRange().getValue());

  // next unique sequence = max existing suffix + 1 (global, never reused)
  const seqVals = table.getColumnByName("Seq No").getRangeBetweenHeaderAndTotal().getValues();
  let maxSeq = 0;
  for (const r of seqVals) { const n = Number(r[0]); if (!isNaN(n) && n > maxSeq) maxSeq = n; }
  const now = new Date();
  const ym = now.getFullYear().toString() + (now.getMonth() + 1).toString().padStart(2, "0");
  const ref = `${prefix}-${ym}-${(maxSeq + 1).toString().padStart(4, "0")}`;
  const serialNow = now.getTime() / 86400000 + 25569 - now.getTimezoneOffset() / 1440;

  let status = String(val("fm_Status") || "Pending");
  let appr = String(val("fm_Appr") || "Pending");
  if (appr === "Pending") status = "Pending";
  const row = [ref, serialNow, val("fm_Name"), val("fm_Email"), val("fm_Mobile"), val("fm_Dept"), val("fm_PurposeCat"),
    val("fm_Purpose"), val("fm_VehType"), val("fm_DepDate"), val("fm_DepTime"), val("fm_RetDate"), val("fm_RetTime"),
    val("fm_From"), val("fm_To"), val("fm_Via"), val("fm_Pax"), val("fm_PaxNames"), val("fm_DriverReq"), val("fm_Veh"),
    val("fm_Driver1"), val("fm_Driver2"), appr, val("fm_ApprBy"), val("fm_ApprDate"), status, val("fm_Remarks"), val("fm_KM"), "No"];

  rec.getProtection().unprotect(PWD);
  const rows = table.getRangeBetweenHeaderAndTotal();
  const firstRef = String(rows.getCell(0, 0).getValue());
  let target: ExcelScript.Range;
  if (table.getRowCount() === 1 && firstRef === "") {       // empty template row -> reuse it
    target = rows.getRow(0);
  } else {
    const prev = rows.getRow(rows.getRowCount() - 1);
    const added = table.addRow(-1);
    target = added.getRange();
    const nCols = target.getColumnCount();
    // make sure calculated columns carry their formulas
    target.getOffsetRange(0, INPUT_COLS).getResizedRange(0, -INPUT_COLS)
      .copyFrom(prev.getOffsetRange(0, INPUT_COLS).getResizedRange(0, -INPUT_COLS), ExcelScript.RangeCopyType.formulas);
  }
  target.getResizedRange(0, INPUT_COLS - target.getColumnCount()).setValues([row]);
  rec.getProtection().protect({ allowAutoFilter: true, allowFormatColumns: true }, PWD);

  setMsg(`Submitted ${ref} at ${now.toLocaleString()}`);
  workbook.getNamedItem("fm_UpdateRef").getRange().setValue(ref);
  return ref;
}
