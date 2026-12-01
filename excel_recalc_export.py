"""Open the workbook in real Excel, recalc, save, scan for errors, export Dashboard to PDF + PNG.
Usage: python excel_recalc_export.py [set YEAR OUTLET CHANNEL CATEGORY for test]"""
import os, sys, time
import win32com.client as win32
HERE = os.path.dirname(os.path.abspath(__file__))
XL = os.path.join(HERE, "Jewellery_Sales_Analytics_Dashboard.xlsx")
PDF = os.path.join(HERE, "LinkedIn_Carousel.pdf")
PNG = os.path.join(HERE, "Dashboard_Preview.png")

xl = win32.DispatchEx("Excel.Application"); xl.Visible = False; xl.DisplayAlerts = False
wb = xl.Workbooks.Open(XL)
try:
    test = sys.argv[1:] if len(sys.argv) > 1 else None
    d = wb.Worksheets("Dashboard")
    if test:
        for addr, v in zip(["C5", "G5", "K5", "O5"], test): d.Range(addr).Value = v
    xl.CalculateFull()
    errs = []
    for ws in wb.Worksheets:
        ur = ws.UsedRange
        vals = ur.Value
        if not isinstance(vals, tuple): continue
        for i, row in enumerate(vals):
            for j, v in enumerate(row):
                if isinstance(v, int) and v < -2146820000:  # COM error codes
                    errs.append(f"{ws.Name}!R{ur.Row+i}C{ur.Column+j}")
    print("errors:", len(errs), errs[:20])
    for addr in ["B3", "B8", "E8", "H8", "K8", "N8", "Q8", "B10", "B14", "B16", "N20", "N22", "N24", "N26", "N28", "N30", "N32", "N34", "N36"]:
        c = d.Range(addr); print(addr, "|", c.Text)
    if not test:
        wb.Save()
        d.ExportAsFixedFormat(0, PDF)
        import pymupdf
        doc = pymupdf.open(PDF)
        print("pages", len(doc)); doc.close()
        # screen-quality snapshots straight from Excel (charts included)
        xl.Visible = True; d.Activate(); xl.ActiveWindow.Zoom = 100
        for name, rng in [("LinkedIn_Main_Dashboard.png", "A1:T96"), ("LinkedIn_Advanced_Analytics.png", "A97:T155")]:
            d.Range(rng).CopyPicture(1, 2)  # xlScreen, xlBitmap
            r = d.Range(rng)
            co = d.ChartObjects().Add(0, 0, r.Width, r.Height)
            co.Activate(); time.sleep(0.5); co.Chart.Paste(); time.sleep(0.5)
            co.Chart.Export(os.path.join(HERE, name)); co.Delete()
            print("exported", name)
finally:
    wb.Close(SaveChanges=False); xl.Quit()
