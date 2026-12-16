// GetNewBookings (Power Automate) - returns bookings not yet notified (Notified = "No") and Approval Status = Pending.
type B = { ref: string; requester: string; email: string; department: string; purpose: string; vehicleType: string;
  depart: string; ret: string; route: string; passengers: number; driverRequired: string };
function main(workbook: ExcelScript.Workbook): B[] {
  const t = workbook.getTable("tblBookings");
  const g = (n: string) => t.getColumnByName(n).getRangeBetweenHeaderAndTotal().getValues().map(r => r[0]);
  const ref = g("Booking Ref"), nt = g("Notified"), ap = g("Approval Status");
  const iso = (s: number) => new Date(Math.round((s - 25569) * 86400000)).toISOString().substring(0, 10);
  const out: B[] = [];
  ref.forEach((r, i) => {
    if (r !== "" && nt[i] === "No" && ap[i] === "Pending")
      out.push({ ref: String(r), requester: String(g("Requester")[i]), email: String(g("Email")[i]), department: String(g("Department")[i]),
        purpose: String(g("Purpose Details")[i]), vehicleType: String(g("Vehicle Type")[i]), depart: iso(Number(g("Departure Date")[i])),
        ret: iso(Number(g("Return Date")[i])), route: String(g("Route")[i]), passengers: Number(g("Passengers")[i]), driverRequired: String(g("Driver Required")[i]) });
  });
  return out;
}
