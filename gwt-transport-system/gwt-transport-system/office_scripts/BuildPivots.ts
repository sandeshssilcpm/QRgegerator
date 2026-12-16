// BuildPivots - creates PivotTables (+ charts and slicers) on a new "Pivot Analysis" sheet from tblBookings.
// Pivots are refreshed with Data > Refresh All (or re-run). Counted-status filtering: use the "Counts" filter field = Yes.
function main(workbook: ExcelScript.Workbook) {
  let sh = workbook.getWorksheet("Pivot Analysis");
  if (sh) sh.delete();
  sh = workbook.addWorksheet("Pivot Analysis");
  const t = workbook.getTable("tblBookings");
  const make = (name: string, cell: string, rows: string[], cols: string[], val: string, agg: ExcelScript.AggregationFunction, filters: string[]) => {
    const p = workbook.addPivotTable(name, t, sh!.getRange(cell));
    for (const r of rows) p.addRowHierarchy(p.getHierarchy(r));
    for (const c of cols) p.addColumnHierarchy(p.getHierarchy(c));
    for (const f of filters) p.addFilterHierarchy(p.getHierarchy(f));
    p.addDataHierarchy(p.getHierarchy(val)).setSummarizeBy(agg);
    return p;
  };
  const p1 = make("pvtDeptStatus", "A6", ["Department"], ["Booking Status"], "Booking Ref", ExcelScript.AggregationFunction.count, ["FY"]);
  const p2 = make("pvtDriverFY", "J6", ["Driver 1"], ["FY"], "Travel Days", ExcelScript.AggregationFunction.sum, ["Counts"]);
  const p3 = make("pvtVehicleMonth", "A30", ["Assigned Vehicle"], ["Dep Month"], "Travel Days", ExcelScript.AggregationFunction.sum, ["Counts"]);
  const p4 = make("pvtPurpose", "J30", ["Purpose Category"], [], "Booking Ref", ExcelScript.AggregationFunction.count, ["FY"]);
  // charts sourced from pivot ranges (Excel turns these into PivotCharts)
  const c1 = sh.addChart(ExcelScript.ChartType.columnStacked, p1.getLayout().getRange()); c1.setPosition("A52", "H68"); c1.getTitle().setText("Bookings by department & status");
  const c2 = sh.addChart(ExcelScript.ChartType.columnClustered, p2.getLayout().getRange()); c2.setPosition("J52", "Q68"); c2.getTitle().setText("Driver travel days by FY");
  const c4 = sh.addChart(ExcelScript.ChartType.pie, p4.getLayout().getRange()); c4.setPosition("J70", "Q86"); c4.getTitle().setText("Purpose breakdown");
  // slicers
  workbook.addSlicer(t, "FY", sh).setPosition(0, 0, 60, 120);
  workbook.addSlicer(t, "Department", sh).setPosition(0, 130, 60, 130);
  workbook.addSlicer(t, "Booking Status", sh).setPosition(0, 270, 60, 130);
  sh.getRange("A1").setValue("GWT Nepal - Pivot Analysis (source: tblBookings)");
}
