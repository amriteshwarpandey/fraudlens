"""Small layer over Excel's COM API used to build the workbook.

Everything it creates is a native Excel object (Power Query, PivotTable, slicer,
chart, conditional format), so the finished file has no dependency on Python.
Needs Windows, desktop Excel 2021 or later, and pywin32.
"""
import os
import re
import shutil
import tempfile
import zipfile

import pythoncom
import win32com.client

MISSING = pythoncom.Missing

INK, MUTED, WHITE = "#191919", "#666666", "#FFFFFF"
PAGE, LINE, HEAD = "#F3F5F8", "#DDE2E8", "#E9EDF2"
# Categorical order is colour-blind-safe for adjacent marks; do not reorder.
BLUE, ORANGE, AQUA, YELLOW = "#257DE0", "#F47230", "#00B894", "#F2A600"
MAGENTA, GREEN, VIOLET, RED = "#EE7FAC", "#008A17", "#6A4CE2", "#EC4647"
SERIES = [BLUE, ORANGE, AQUA, YELLOW, MAGENTA, GREEN, VIOLET, RED]
GREY = "#A9B1BB"
INPUT_FILL, INPUT_INK = "#FFF9DB", "#0000FF"
BADGE = {
    "good": ("#DDF3E4", "#0B5D1E"),
    "warn": ("#FFF0CC", "#7A4B00"),
    "bad": ("#FBDADA", "#8E1B1B"),
    "info": ("#DCEBFD", "#0E3D7E"),
    "none": ("#ECEFF3", "#555555"),
}

COLUMN, BAR, STACKED_COLUMN, STACKED_BAR = 51, 57, 52, 58
LINE_CHART, LINE_MARKERS, SCATTER, AREA, DOUGHNUT = 4, 65, -4169, 1, -4120
STACKED_AREA, HISTOGRAM, BOXWHISKER = 76, 118, 121

INR_CRORE = '[>=10000000]"₹"##\\,##\\,##\\,##0;[>=100000]"₹"##\\,##\\,##0;"₹"#,##0'
INR = '[>=100000]"₹"##\\,##\\,##0;[<=-100000]-"₹"##\\,##\\,##0;"₹"#,##0'


def rgb(hex_):
    h = hex_.lstrip("#")
    return int(h[0:2], 16) + int(h[2:4], 16) * 256 + int(h[4:6], 16) * 65536


def col(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


class Kit:
    def __init__(self, path, accent, author):
        self.shots = []
        self.path, self.accent = os.path.abspath(path), accent
        self.app = win32com.client.DispatchEx("Excel.Application")
        self.app.Visible = False
        self.app.DisplayAlerts = False
        self.app.ScreenUpdating = False
        self.wb = self.app.Workbooks.Add(-4167)
        self.app.Calculation = -4135
        self.wb.Styles("Normal").Font.Name = "Segoe UI"
        self.wb.Styles("Normal").Font.Size = 10
        self.author = author
        self.wb.BuiltinDocumentProperties("Author").Value = author
        self.app.UserName  # touch: fails early if Excel is not activated
        self._first = True
        if os.path.exists(self.path):
            os.remove(self.path)
        self.wb.SaveAs(self.path, 51)

    # ---- sheets and cells -------------------------------------------------
    def sheet(self, name, title=None, subtitle=None, widths=None, page=False, tab=None, last_col=30):
        if self._first:
            ws, self._first = self.wb.Worksheets(1), False
        else:
            ws = self.wb.Worksheets.Add(MISSING, self.wb.Worksheets(self.wb.Worksheets.Count))
        ws.Name = name
        ws.Activate()
        self.app.ActiveWindow.DisplayGridlines = False
        ws.Tab.Color = rgb(tab or self.accent)
        if page:
            ws.Cells.Interior.Color = rgb(PAGE)
        for k, v in (widths or {}).items():
            ws.Columns(k).ColumnWidth = v
        if title:
            band = ws.Range(ws.Cells(1, 1), ws.Cells(2, last_col))
            band.Interior.Color = rgb(self.accent)
            band.Font.Color = rgb(WHITE)
            ws.Rows(1).RowHeight, ws.Rows(2).RowHeight = 30, 20
            ws.Range("B1").Value = title
            ws.Range("B1").Font.Size = 17
            ws.Range("B1").Font.Bold = True
            ws.Range("B1").VerticalAlignment = -4107
            self.put(ws, "B2", subtitle or "")
            ws.Range("B2").VerticalAlignment = -4160
        return ws

    def put(self, ws, addr, value, fmt=None, bold=None, color=None, fill=None, size=None,
            align=None, wrap=None, italic=None):
        r = ws.Range(addr)
        if isinstance(value, str) and value.startswith("="):
            r.Formula2 = value
        elif value is not None:
            r.Value = value
        self.style(r, fmt, bold, color, fill, size, align, wrap, italic)
        return r

    def cells(self, ws, row, spans, values, **style):
        """Write one dashboard table row into merged column spans."""
        for i, ((a, b), v) in enumerate(zip(spans, values)):
            ws.Range(f"{a}{row}:{b}{row}").Merge()
            r = self.put(ws, f"{a}{row}", v, **style)
            if i == 0:
                r.IndentLevel = 1

    def heading(self, ws, addr, text, note=None, note_at=None):
        self.put(ws, addr, text, bold=True, size=11).IndentLevel = 1
        if note:
            self.put(ws, note_at, note, color=MUTED, size=9)

    def style(self, r, fmt=None, bold=None, color=None, fill=None, size=None, align=None,
              wrap=None, italic=None):
        if fmt:
            r.NumberFormat = fmt
        if bold is not None:
            r.Font.Bold = bold
        if italic is not None:
            r.Font.Italic = italic
        if color:
            r.Font.Color = rgb(color)
        if fill:
            r.Interior.Color = rgb(fill)
        if size:
            r.Font.Size = size
        if align:
            r.HorizontalAlignment = {"l": -4131, "c": -4108, "r": -4152}[align]
        if wrap is not None:
            r.WrapText = wrap
            r.VerticalAlignment = -4160

    def grid(self, ws, top, left, rows):
        """Write a rectangular block of values/formulas in one call."""
        width = max(len(r) for r in rows)
        data = tuple(tuple(list(r) + [None] * (width - len(r))) for r in rows)
        rng = ws.Range(ws.Cells(top, left), ws.Cells(top + len(rows) - 1, left + width - 1))
        rng.Formula2 = data
        return rng

    def header(self, ws, top, left, labels, height=32):
        r = self.grid(ws, top, left, [labels])
        self.style(r, bold=True, color=INK, fill=HEAD, wrap=True)
        r.VerticalAlignment = -4108
        r.Borders(9).Color = rgb(GREY)
        ws.Rows(top).RowHeight = height
        return r

    def section(self, ws, addr, text, note=None):
        self.put(ws, addr, text, bold=True, size=12, color=self.accent)
        if note:
            c = ws.Cells(ws.Range(addr).Row + 1, ws.Range(addr).Column)
            c.Value = note
            self.style(c, color=MUTED, size=9)

    def table_lines(self, rng):
        for i in (9, 12):
            try:
                rng.Borders(i).Color = rgb(LINE)
            except pythoncom.com_error:
                pass

    def name(self, name, ws, addr):
        self.wb.Names.Add(name, "='%s'!%s" % (ws.Name, ws.Range(addr).Address))

    def input(self, ws, addr, value, name=None, fmt=None, choices=None, lo=None, hi=None):
        r = self.put(ws, addr, value, fmt=fmt, color=INPUT_INK, fill=INPUT_FILL)
        for i in (7, 8, 9, 10):
            r.Borders(i).Color = rgb("#E2CF7A")
        if name:
            self.name(name, ws, addr)
        if choices:
            r.Validation.Delete()
            r.Validation.Add(3, 1, 1, choices)
        elif lo is not None:
            r.Validation.Delete()
            r.Validation.Add(2, 1, 1, str(lo), str(hi))
            r.Validation.ErrorMessage = "Enter a value between %s and %s." % (lo, hi)
        return r

    def card(self, ws, rng, label, value, fmt=None, sub=None, color=INK, size=20):
        """KPI card: three stacked merged rows (label, value, context)."""
        r = ws.Range(rng)
        r.Interior.Color = rgb(WHITE)
        self.outline(r)
        t, l, w = r.Row, r.Column, r.Columns.Count
        for i, (v, s) in enumerate(((label, 9), (value, size), (sub or "", 9))):
            m = ws.Range(ws.Cells(t + i, l), ws.Cells(t + i, l + w - 1))
            m.Merge()
            m.HorizontalAlignment = -4131
            m.IndentLevel = 1
            m.VerticalAlignment = -4108
            self.put(ws, ws.Cells(t + i, l).Address, v, size=s, color=color if i == 1 else MUTED,
                     bold=(i == 1), fmt=fmt if i == 1 else None)
            m.ShrinkToFit = True
        ws.Rows(t).RowHeight, ws.Rows(t + 1).RowHeight, ws.Rows(t + 2).RowHeight = 20, 32, 20

    def outline(self, r):
        for i in (7, 8, 9, 10):
            r.Borders(i).LineStyle = 1
            r.Borders(i).Color = rgb(LINE)

    def panel(self, ws, rng):
        r = ws.Range(rng)
        r.Interior.Color = rgb(WHITE)
        self.outline(r)
        return r

    # ---- conditional formats ---------------------------------------------
    def badges(self, rng, mapping):
        for text, kind in mapping.items():
            f = rng.FormatConditions.Add(1, 3, '="%s"' % text)
            fill, ink = BADGE[kind]
            f.Interior.Color, f.Font.Color = rgb(fill), rgb(ink)
            f.Font.Bold = True

    def heat(self, rng, lo=None, hi=None, high="#EC7A5C", low="#FFFFFF"):
        f = rng.FormatConditions.AddColorScale(2)
        for i, (v, c) in enumerate(((lo, low), (hi, high)), 1):
            k = f.ColorScaleCriteria(i)
            if v is None:
                k.Type = 1 if i == 1 else 2
            else:
                k.Type, k.Value = 0, v
            k.FormatColor.Color = rgb(c)

    def diverge(self, rng, low=RED, high=BLUE, mid=0):
        f = rng.FormatConditions.AddColorScale(3)
        for i, (t, v, c) in enumerate(((1, None, low), (0, mid, "#F4F4F4"), (2, None, high)), 1):
            k = f.ColorScaleCriteria(i)
            k.Type = t
            if v is not None:
                k.Value = v
            k.FormatColor.Color = rgb(c)

    def bars(self, rng, color=BLUE, hi=None):
        f = rng.FormatConditions.AddDatabar()
        f.BarColor.Color = rgb(color)
        f.BarFillType = 0
        f.MinPoint.Modify(0, 0)
        if hi is not None:
            f.MaxPoint.Modify(0, hi)

    def rule(self, rng, formula, fill=None, ink=None, bold=None):
        rng.Worksheet.Activate()
        rng.Cells(1, 1).Select()
        f = rng.FormatConditions.Add(2, 3, formula)
        if fill:
            f.Interior.Color = rgb(fill)
        if ink:
            f.Font.Color = rgb(ink)
        if bold:
            f.Font.Bold = True

    # ---- Power Query ------------------------------------------------------
    def queries(self, folder):
        """Register every .m file in `folder` as a workbook query."""
        self.wb.Queries.FastCombine = True
        for f in sorted(os.listdir(folder)):
            if f.endswith(".m"):
                with open(os.path.join(folder, f), encoding="utf-8") as fh:
                    self.wb.Queries.Add(f[:-2], fh.read())

    def load(self, query, ws, addr, table, formats=None):
        lo = ws.ListObjects.Add(
            0, 'OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;'
               'Location=%s;Extended Properties=""' % query, True, 1, ws.Range(addr))
        qt = lo.QueryTable
        qt.CommandType = 2
        qt.CommandText = ["SELECT * FROM [%s]" % query]
        qt.PreserveFormatting = True
        qt.AdjustColumnWidth = False
        qt.Refresh(False)
        lo.Name = table
        lo.TableStyle = "TableStyleLight1"
        self.style(lo.HeaderRowRange, bold=True, fill=HEAD)
        for c, f in (formats or {}).items():
            lo.ListColumns(c).DataBodyRange.NumberFormat = f
        return lo

    def calc_column(self, lo, name, formula, fmt=None):
        c = lo.ListColumns.Add()
        c.Name = name
        c.DataBodyRange.Formula2 = formula
        if fmt:
            c.DataBodyRange.NumberFormat = fmt
        self.style(lo.HeaderRowRange.Cells(1, lo.ListColumns.Count), bold=True, fill="#DCEBFD")
        return c

    # ---- pivots, slicers, charts -----------------------------------------
    def pivot(self, source, ws, addr, name, rows, values, cols=(), cache=None, tabular=True):
        """values: (field, caption, function, format)."""
        pc = cache or self.wb.PivotCaches().Create(1, source)
        pt = pc.CreatePivotTable(ws.Range(addr), name)
        pt.ManualUpdate = True
        for i, f in enumerate(rows, 1):
            pt.PivotFields(f).Orientation = 1
            pt.PivotFields(f).Position = i
        for i, f in enumerate(cols, 1):
            pt.PivotFields(f).Orientation = 2
            pt.PivotFields(f).Position = i
        for f, caption, fn, fmt in values:
            d = pt.AddDataField(pt.PivotFields(f), caption, fn)
            d.NumberFormat = fmt
        if tabular:
            pt.RowAxisLayout(1)
        pt.TableStyle2 = "PivotStyleLight1"
        pt.HasAutoFormat = False
        pt.ManualUpdate = False
        return pt

    def slicer(self, pivots, field, ws, box, caption=None, columns=1, row_height=None):
        sc = self.wb.SlicerCaches.Add2(pivots[0], field)
        r = ws.Range(box)
        s = sc.Slicers.Add(ws, MISSING, "sl_" + re.sub(r"\W", "", field), caption or field,
                           r.Top, r.Left, r.Width, r.Height)
        s.Top, s.Left, s.Width, s.Height = r.Top + 2, r.Left + 3, r.Width - 6, r.Height - 4
        s.Caption = caption or field.replace("_", " ")
        if columns > 1:
            s.NumberOfColumns = columns
        s.Style = "SlicerStyleLight1"
        for p in pivots[1:]:
            sc.PivotTables.AddPivotTable(p)
        if row_height:
            s.RowHeight = row_height
        return s

    def _frame(self, ws, kind, box):
        r = ws.Range(box)
        sh = ws.Shapes.AddChart2(-1, kind, r.Left + 2, r.Top + 2, r.Width - 4, r.Height - 4)
        return sh, sh.Chart

    def _dress(self, ch, title, legend, fmt, xfmt=None, ytitle=None, xtitle=None, axes=True):
        ch.ChartArea.Font.Name = "Segoe UI"
        ch.HasTitle = True
        ch.ChartTitle.Text = title
        f = ch.ChartTitle.Format.TextFrame2.TextRange.Font
        f.Size, f.Bold = 11, True
        f.Fill.ForeColor.RGB = rgb(INK)
        ch.ChartTitle.Left = 4
        ch.HasLegend = bool(legend)
        if legend:
            ch.Legend.Position = -4160 if legend is True else legend
            ch.Legend.Font.Size, ch.Legend.Font.Color = 9, rgb(MUTED)
        ch.ChartArea.Format.Fill.ForeColor.RGB = rgb(WHITE)
        ch.ChartArea.Format.Line.Visible = False
        if axes:
            for a in (1, 2):
                ax = ch.Axes(a)
                ax.TickLabels.Font.Size, ax.TickLabels.Font.Color = 9, rgb(MUTED)
                ax.Format.Line.ForeColor.RGB = rgb(LINE)
            v = ch.Axes(2)
            v.HasMajorGridlines = True
            v.MajorGridlines.Format.Line.ForeColor.RGB = rgb("#EBEEF2")
            v.Format.Line.Visible = False
            if fmt:
                v.TickLabels.NumberFormat = fmt
            if xfmt:
                ch.Axes(1).TickLabels.NumberFormat = xfmt
            for a, t in ((1, xtitle), (2, ytitle)):
                if t:
                    ch.Axes(a).HasTitle = True
                    ch.Axes(a).AxisTitle.Text = t
                    ch.Axes(a).AxisTitle.Font.Size = 9
                    ch.Axes(a).AxisTitle.Font.Bold = False
                    ch.Axes(a).AxisTitle.Font.Color = rgb(MUTED)

    def chart(self, ws, kind, box, title, series, legend=None, fmt=None, xfmt=None, gap=60,
              labels=None, xtitle=None, ytitle=None, reverse=False, lo=None, hi=None):
        """series: dicts with name, x, y (ranges) and optional color, kind, weight, dash."""
        ws.Activate()
        ws.Range("A1").Select()
        sh, ch = self._frame(ws, kind, box)
        while ch.SeriesCollection().Count:
            ch.SeriesCollection(1).Delete()
        for i, d in enumerate(series):
            s = ch.SeriesCollection().NewSeries()
            s.Name = d["name"]
            s.Values = d["y"]
            if d.get("x") is not None:
                s.XValues = d["x"]
            k = d.get("kind", kind)
            if k != kind:
                s.ChartType = k
            c = rgb(d.get("color", SERIES[i]))
            if k in (LINE_CHART, LINE_MARKERS):
                s.Format.Line.ForeColor.RGB = c
                s.Format.Line.Weight = d.get("weight", 2)
                if d.get("dash"):
                    s.Format.Line.DashStyle = 4
                if k == LINE_MARKERS:
                    s.MarkerStyle, s.MarkerSize = 8, 6
                    s.MarkerBackgroundColor = s.MarkerForegroundColor = c
            elif k == SCATTER:
                s.MarkerStyle, s.MarkerSize = 8, d.get("size", 8)
                s.Format.Fill.ForeColor.RGB = c
                s.MarkerForegroundColor = rgb(WHITE)
            elif k != DOUGHNUT:
                s.Format.Fill.ForeColor.RGB = c
                if k in (STACKED_COLUMN, STACKED_BAR, STACKED_AREA):
                    s.Format.Line.ForeColor.RGB = rgb(WHITE)
                    s.Format.Line.Weight = 1
            if d.get("labels") or labels:
                s.HasDataLabels = True
                s.DataLabels().Font.Size = 9
                s.DataLabels().Font.Color = rgb(INK)
                if d.get("labels") or isinstance(labels, str):
                    s.DataLabels().NumberFormat = d.get("labels") or labels
        if kind in (COLUMN, BAR, STACKED_COLUMN, STACKED_BAR):
            ch.ChartGroups(1).GapWidth = gap
            ch.ChartGroups(1).Overlap = 100 if kind in (STACKED_COLUMN, STACKED_BAR) else -5
        self._dress(ch, title, legend if legend is not None else len(series) > 1, fmt, xfmt,
                    ytitle, xtitle, axes=kind != DOUGHNUT)
        if kind in (BAR, STACKED_BAR):
            self._bar_axes(ch, bool(labels or series[0].get("labels")))
        if lo is not None:
            ch.Axes(2).MinimumScale = lo
        if hi is not None:
            ch.Axes(2).MaximumScale = hi
        if kind in (LINE_CHART, LINE_MARKERS, COLUMN, STACKED_COLUMN, AREA):
            ch.Axes(1).TickLabelPosition = -4134
        return ch

    def _bar_axes(self, ch, labelled):
        """First category on top; drop the value axis when every bar is labelled."""
        ch.Axes(1).ReversePlotOrder = True
        if labelled:
            ch.Axes(2).HasMajorGridlines = False
            ch.Axes(2).Delete()
        else:
            ch.Axes(1).Crosses = 2

    def pivot_chart(self, ws, kind, box, title, pt, colors=None, fmt=None, legend=None, gap=60, labels=None):
        ws.Activate()
        ws.Range("A1").Select()
        sh, ch = self._frame(ws, kind, box)
        ch.SetSourceData(pt.TableRange1)
        ch.ChartType = kind
        ch.ShowAllFieldButtons = False
        n = ch.SeriesCollection().Count
        for i in range(1, n + 1):
            s = ch.SeriesCollection(i)
            c = rgb((colors or SERIES)[(i - 1) % 8])
            if kind in (LINE_CHART, LINE_MARKERS):
                s.Format.Line.ForeColor.RGB = c
                s.Format.Line.Weight = 2
            else:
                s.Format.Fill.ForeColor.RGB = c
            if labels:
                s.HasDataLabels = True
                s.DataLabels().NumberFormat = labels
                s.DataLabels().Font.Size = 9
        if kind in (COLUMN, BAR, STACKED_COLUMN, STACKED_BAR):
            ch.ChartGroups(1).GapWidth = gap
        self._dress(ch, title, legend if legend is not None else n > 1, fmt)
        if kind in (BAR, STACKED_BAR):
            self._bar_axes(ch, bool(labels))
        return ch

    def stat_chart(self, ws, kind, box, title, source):
        """Histogram / box-and-whisker (the Excel 2016+ chart family)."""
        source.Worksheet.Activate()
        source.Select()
        r = ws.Range(box)
        sh = source.Worksheet.Shapes.AddChart2(-1, kind, r.Left + 2, r.Top + 2, r.Width - 4, r.Height - 4)
        if source.Worksheet.Name != ws.Name:
            sh.Cut()
            ws.Activate()
            ws.Range(box).Cells(1, 1).Select()
            ws.Paste()
            sh = ws.Shapes(ws.Shapes.Count)
            sh.Left, sh.Top, sh.Width, sh.Height = r.Left + 2, r.Top + 2, r.Width - 4, r.Height - 4
        ch = sh.Chart
        ch.HasTitle = True
        ch.ChartTitle.Text = title
        f = ch.ChartTitle.Format.TextFrame2.TextRange.Font
        f.Size, f.Bold = 11, True
        f.Fill.ForeColor.RGB = rgb(INK)
        ch.ChartArea.Format.Line.Visible = False
        ch.FullSeriesCollection(1).Format.Fill.ForeColor.RGB = rgb(BLUE)
        return ch

    # ---- finish -----------------------------------------------------------
    def calculate(self):
        self.app.Calculation = -4105
        self.app.CalculateFull()

    def errors(self):
        bad = []
        for ws in self.wb.Worksheets:
            used = ws.UsedRange
            vals, r0, c0 = used.Value, used.Row, used.Column
            if not isinstance(vals, tuple):
                vals = ((vals,),)
            for i, row in enumerate(vals):
                for j, v in enumerate(row):
                    if isinstance(v, int) and -2146826290 <= v <= -2146826240:
                        bad.append("%s!%s%d" % (ws.Name, col(c0 + j), r0 + i))
        return bad

    def page(self, ws, area, landscape=True):
        p = ws.PageSetup
        p.PrintArea = area
        p.Orientation = 2 if landscape else 1
        p.Zoom = False
        p.FitToPagesWide, p.FitToPagesTall = 1, 1
        p.CenterHorizontally = True
        for m in ("LeftMargin", "RightMargin", "TopMargin", "BottomMargin"):
            setattr(p, m, 18)

    def freeze(self, ws, addr):
        ws.Activate()
        w = self.app.ActiveWindow
        w.FreezePanes = False
        w.ScrollRow = w.ScrollColumn = 1
        ws.Range(addr).Select()
        w.FreezePanes = True

    def png(self, ws, out):
        """Ask for a picture of a sheet. finish() takes them all."""
        self.shots.append((ws.Name, out))

    def _shoot(self, ws, out, width=1800):
        import pypdfium2
        from PIL import Image, ImageChops
        os.makedirs(os.path.dirname(out), exist_ok=True)
        ws.Activate()
        ws.Range("A1").Select()          # with a chart selected Excel would export only that chart
        pdf = os.path.join(tempfile.mkdtemp(), "p.pdf")
        ws.ExportAsFixedFormat(0, pdf)
        doc = pypdfium2.PdfDocument(pdf)
        im = doc[0].render(scale=4).to_pil().convert("RGB")
        doc.close()
        box = ImageChops.difference(im, Image.new("RGB", im.size, "white")).getbbox()
        im = im.crop(box)
        im = im.resize((width, int(im.height * width / im.width)), Image.LANCZOS)
        im.quantize(256).save(out, optimize=True)
        shutil.rmtree(os.path.dirname(pdf))

    def finish(self, first_sheet):
        for ws in self.wb.Worksheets:
            if ws.Visible == -1:
                ws.Activate()
                if not self.app.ActiveWindow.FreezePanes:
                    ws.Range("A1").Select()
                self.app.ActiveWindow.ScrollRow = 1
                self.app.ActiveWindow.ScrollColumn = 1
        self.wb.Worksheets(first_sheet).Activate()
        self.wb.Save()
        # Excel draws new slicers with the wrong button height until the file is reopened
        self.wb.Close(False)
        self.wb = self.app.Workbooks.Open(self.path, 0, True)
        for name, out in self.shots:
            self._shoot(self.wb.Worksheets(name), out)
        self.close()
        scrub(self.path, self.author)

    def close(self):
        app, wb, self.app, self.wb = self.app, self.wb, None, None
        try:
            if app is not None:
                wb.Close(False)
                app.Quit()
        except (pythoncom.com_error, AttributeError):
            pass                         # Excel has already gone


def scrub(path, author):
    """Remove the build machine's folder path and account name from the saved file."""
    root = os.path.dirname(path)
    tmp = path + ".tmp"
    with zipfile.ZipFile(path) as zi, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
        for item in zi.infolist():
            data = zi.read(item.filename)
            if item.filename.endswith(".xml") and not item.filename.startswith("customXml"):
                t = data.decode("utf-8")
                t = re.sub(r"<mc:AlternateContent[^>]*><mc:Choice Requires=\"x15\"><x15ac:absPath.*?"
                           r"</mc:AlternateContent>", "", t, flags=re.S)
                t = re.sub(re.escape(root), lambda m: "C:\\Projects\\" + os.path.basename(root), t, flags=re.I)
                if item.filename == "docProps/core.xml":
                    t = re.sub(r"(<(dc:creator|cp:lastModifiedBy)>).*?(</)", r"\g<1>%s\g<3>" % author, t)
                t = re.sub(r'(<scenario [^>]*?)user="[^"]*"', r'\g<1>user="%s"' % author, t)
                t = re.sub(r'(<scenario [^>]*?)comment="Created by [^"]*"', r'\g<1>comment=""', t)
                if "pivotCacheDefinition" in item.filename:
                    t = re.sub(r'refreshedBy="[^"]*"', 'refreshedBy="%s"' % author, t)
                data = t.encode("utf-8")
            zo.writestr(item, data)
    os.replace(tmp, path)
