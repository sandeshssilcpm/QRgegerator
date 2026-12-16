// LoadBooking - type a reference in fm_UpdateRef, run this to pull that record into the form.
function main(workbook: ExcelScript.Workbook): string {
  const ref = String(workbook.getNamedItem("fm_UpdateRef").getRange().getValue()).trim();
  const table = workbook.getTable("tblBookings");
  const col = (n: string) => table.getColumnByName(n).getRangeBetweenHeaderAndTotal().getValues().map(r => r[0]);
  const idx = col("Booking Ref").indexOf(ref);
  if (idx < 0) { workbook.getNamedItem("fm_Msg").getRange().setValue("Reference not found: " + ref); return "not found"; }
  const map: [string, string][] = [["fm_Name","Requester"],["fm_Email","Email"],["fm_Mobile","Mobile"],["fm_Dept","Department"],
    ["fm_PurposeCat","Purpose Category"],["fm_Purpose","Purpose Details"],["fm_VehType","Vehicle Type"],["fm_DepDate","Departure Date"],
    ["fm_DepTime","Departure Time"],["fm_RetDate","Return Date"],["fm_RetTime","Return Time"],["fm_From","From"],["fm_To","To"],
    ["fm_Via","Via"],["fm_Pax","Passengers"],["fm_PaxNames","Passenger Names"],["fm_DriverReq","Driver Required"],["fm_Veh","Assigned Vehicle"],
    ["fm_Driver1","Driver 1"],["fm_Driver2","Driver 2"],["fm_Appr","Approval Status"],["fm_ApprBy","Approved By"],["fm_ApprDate","Approval Date"],
    ["fm_Status","Booking Status"],["fm_Remarks","Remarks"],["fm_KM","Trip KM"]];
  for (const [n, c] of map) workbook.getNamedItem(n).getRange().setValue(col(c)[idx] as string | number);
  workbook.getNamedItem("fm_Msg").getRange().setValue("Loaded " + ref);
  return "ok";
}
