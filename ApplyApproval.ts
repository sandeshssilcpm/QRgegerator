// ApplyApproval (Power Automate) - records the approver's decision (+ optional assignment) and marks the booking as notified.
function main(workbook: ExcelScript.Workbook, bookingRef: string, decision: string, approver: string,
              comments: string, vehicle: string, driver1: string, driver2: string) {
  const PWD = "GWT@2026";
  const t = workbook.getTable("tblBookings");
  const refs = t.getColumnByName("Booking Ref").getRangeBetweenHeaderAndTotal().getValues().map(r => r[0]);
  const i = refs.indexOf(bookingRef);
  if (i < 0) return { ok: false, message: "Reference not found" };
  const sh = workbook.getWorksheet("Booking Records");
  sh.getProtection().unprotect(PWD);
  const put = (c: string, v: string | number) => t.getColumnByName(c).getRangeBetweenHeaderAndTotal().getCell(i, 0).setValue(v);
  const approved = decision.toLowerCase().startsWith("approve");
  put("Approval Status", approved ? "Approved" : "Rejected");
  put("Booking Status", approved ? "Approved" : "Rejected");
  put("Approved By", approver);
  put("Approval Date", Math.floor(Date.now() / 86400000) + 25569);
  if (comments) put("Remarks", comments);
  if (approved) { if (vehicle) put("Assigned Vehicle", vehicle); if (driver1) put("Driver 1", driver1); if (driver2) put("Driver 2", driver2); }
  put("Notified", "Yes");
  sh.getProtection().protect({ allowAutoFilter: true, allowFormatColumns: true }, PWD);
  const g = (c: string) => t.getColumnByName(c).getRangeBetweenHeaderAndTotal().getCell(i, 0).getValue();
  return { ok: true, status: g("Booking Status"), requester: g("Requester"), email: g("Email"), route: g("Route"),
           vehicle: g("Assigned Vehicle"), driver1: g("Driver 1"), driver2: g("Driver 2"), dataCheck: g("Data Check") };
}
