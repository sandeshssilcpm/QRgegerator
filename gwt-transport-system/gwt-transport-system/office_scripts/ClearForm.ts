// ClearForm - empties every input cell on the Booking Form and restores defaults.
function main(workbook: ExcelScript.Workbook) {
  const names = ["fm_Name","fm_Dept","fm_Email","fm_Mobile","fm_PurposeCat","fm_VehType","fm_Purpose","fm_DepDate","fm_DepTime",
    "fm_RetDate","fm_RetTime","fm_From","fm_To","fm_Via","fm_Pax","fm_DriverReq","fm_PaxNames","fm_Veh","fm_Driver1","fm_Driver2",
    "fm_ApprBy","fm_ApprDate","fm_KM","fm_Remarks","fm_UpdateRef","fm_Msg"];
  for (const n of names) workbook.getNamedItem(n).getRange().clear(ExcelScript.ClearApplyTo.contents);
  workbook.getNamedItem("fm_Appr").getRange().setValue("Pending");
  workbook.getNamedItem("fm_Status").getRange().setValue("Pending");
  workbook.getNamedItem("fm_Msg").getRange().setValue("Form cleared.");
}
