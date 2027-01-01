"""Build FraudLens.xlsx from data/raw through Excel itself (Windows + Excel 2021 or later)."""
import os
import sys

from excel_kit import (BAR, BLUE, COLUMN, GREY, INK, INR, INR_CRORE, LINE_MARKERS, MUTED, ORANGE, RED, SCATTER, STACKED_COLUMN, YELLOW, Kit, col, rgb)

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
AUTHOR = "Amriteshwar Pandey"
k = Kit(os.path.join(ROOT, "FraudLens.xlsx"), "#7A1F2B", AUTHOR)
T = "tblTx"
RULES = ["Amount", "Velocity", "Failures", "Travel", "Night", "Rare city"]
COLS = ["P_Amount", "P_Velocity", "P_Failures", "P_Travel", "P_Night", "P_City"]


def build():
    dash = k.sheet("Dashboard", "FraudLens", "Transactions worth a second look. A high score asks for a review. It does not prove fraud",
                   widths={"A": 2, "B:Y": 6.6, "Z": 2}, page=True, last_col=26)
    inv = k.sheet("Investigation", "Investigation queue", "Highest scores first. Record each decision in the yellow log on the right",
                  widths={"A": 2, "B": 7, "C:J": 13, "K": 42, "L": 14, "M": 3, "N": 13, "O": 15, "P": 40, "Q": 13}, last_col=18)
    case = k.sheet("Case_File", "Case file", "Type a transaction ID and read why it was flagged", widths={"A": 2, "B": 30, "C": 18, "D": 11, "E": 46, "F": 3, "G:M": 14}, last_col=14)
    test = k.sheet("Model_Test", "How good are the rules?", "Measured against the planted cases. The score itself never sees these answers",
                   widths={"A": 2, "B": 24, "C:K": 13}, last_col=12)
    prof = k.sheet("Customers", "Customer profiles", "What is normal for each customer. Blue headers are formulas on top of the Power Query table", widths={"A": 2, "B:N": 13}, last_col=14)
    piv = k.sheet("Pivots", "PivotTables", "Source of the sliced dashboard charts", widths={"A": 2, "B:L": 14}, last_col=14)
    sett = k.sheet("Settings", "Rules and thresholds", "Yellow cells are inputs. Every score recalculates from them",
                   widths={"A": 2, "B": 34, "C:E": 15, "F": 78}, tab="#F2A600", last_col=7)
    data = k.sheet("Data_Transactions", tab=GREY)
    truth = k.sheet("Data_Known_Fraud", tab=GREY, widths={"A:B": 18})
    dq = k.sheet("Data_Quality", "Data quality log", "What Power Query repaired in the raw files", widths={"A": 2, "B": 48, "C": 12}, tab=GREY, last_col=10)

    settings(sett)
    k.app.Calculate()
    k.queries(os.path.join(ROOT, "power-query"))
    tx = k.load("Fact_Txn", data, "A1", T, {"Timestamp": "dd-mmm-yy hh:mm", "Month": "mmm-yy", "Amount": "#,##0.00", "Hours_Since_Previous": "0.0"})
    k.load("Known_Fraud", truth, "A1", "tblKnown")
    k.load("Data_Quality", dq, "B5", "tblDQ", {"Rows": "#,##0"})
    customers(prof)
    score(tx, data)
    investigation(inv)
    k.app.Calculate()
    model_test(test)
    case_file(case)
    pts = pivots(piv)
    k.app.Calculate()
    dashboard(dash, test, pts)
    k.calculate()


def settings(ws):
    k.section(ws, "B4", "Points per rule (the total is capped at 100)")
    k.header(ws, 5, 2, ["Rule", "Most points", "Starts at", "Full points at", "How it works"], 20)
    rows = [("Unusual amount", "Amount", 50, 3, 8, "0.0", "Z = (amount − customer's mean) / standard deviation, leaving out the transaction being judged"),
            ("Many transactions in one hour", "Velocity", 30, 3, 5, "0", "Count for the same customer in the 60 minutes up to this transaction"),
            ("Failed attempts in 24 hours", "Failures", 30, 2, 4, "0", "Failed transactions of the same customer, this one included"),
            ("Impossible travel, km per hour", "Travel", 45, 500, 900, "0", "Distance from the previous transaction's city divided by the time between them")]
    for i, (a, n, p, lo, hi, f, why) in enumerate(rows, 6):
        k.put(ws, f"B{i}", a)
        k.input(ws, f"C{i}", p, "pt" + n, "0", lo=0, hi=100)
        k.input(ws, f"D{i}", lo, "lo" + n, f)
        k.input(ws, f"E{i}", hi, "hi" + n, f)
        k.put(ws, f"F{i}", why, color=MUTED)
    k.put(ws, "B10", "Night-time, new for the customer")
    k.input(ws, "C10", 10, "ptNight", "0")
    k.input(ws, "D10", 5, "NightEnd", "0")
    k.put(ws, "F10", "Between midnight and this hour, unless the customer is often active at night (share below)", color=MUTED)
    k.put(ws, "B11", "City the customer hardly uses")
    k.input(ws, "C11", 10, "ptCity", "0")
    k.input(ws, "D11", 2, "RareVisits", "0")
    k.put(ws, "F11", "Not the home city, and at most this many transactions there in the whole period", color=MUTED)
    k.section(ws, "B14", "Classes and helpers")
    for i, (a, n, v, f, why) in enumerate([("Review from", "ReviewFrom", 40, "0", "Scores from here go into the queue"),
                                           ("High priority from", "HighFrom", 60, "0", "Look at these first"),
                                           ("Active at night from", "NightOwl", .1, "0%", "Customers above this night share get no night points"),
                                           ("IQR multiplier", "IQRx", 3, "0.0", "Second outlier test: Q3 + multiplier × (Q3 − Q1). Amounts are skewed, so 3 is used and not 1.5")], 15):
        k.put(ws, f"B{i}", a)
        k.input(ws, f"C{i}", v, n, f)
        k.put(ws, f"F{i}", why, color=MUTED)
    k.section(ws, "B21", "Data source")
    k.put(ws, "B22", "Raw data folder")
    k.put(ws, "C22", '=LEFT(CELL("filename",A1),FIND("[",CELL("filename",A1))-1)&"data\\raw\\"')
    k.name("DataFolder", ws, "C22")
    k.put(ws, "B23", "Follows the workbook automatically. If the file is on OneDrive, type a local folder path here instead.", color=MUTED, size=9)


def customers(ws):
    lo = k.load("Dim_Customer", ws, "B4", "tblCust")
    me = f"{T}[Customer_ID],[@[Customer_ID]]"
    pool = f'FILTER({T}[Amount],({T}[Customer_ID]=[@[Customer_ID]])*({T}[Status]="Success"))'
    for n, f, fmt in [("Payments", f'=COUNTIFS({me},{T}[Status],"Success")', "0"),
                      ("Sum_Amount", f'=SUMIFS({T}[Amount],{me},{T}[Status],"Success")', "#,##0"),
                      ("Sum_Squares", f"=SUMSQ({pool})", "0.00E+00"),
                      ("Mean", "=[@[Sum_Amount]]/[@Payments]", "#,##0"),
                      ("Std_Dev", f"=STDEV.S({pool})", "#,##0"),
                      ("IQR_Limit", f"=LET(a,{pool},q,QUARTILE.INC(a,3),q+IQRx*(q-QUARTILE.INC(a,1)))", "#,##0"),
                      ("Night_Share", f'=COUNTIFS({me},{T}[Hour],"<"&NightEnd)/COUNTIFS({me})', "0%")]:
        k.calc_column(lo, n, f, fmt)
    ws.Rows(4).RowHeight = 22
    k.freeze(ws, "C5")


def score(lo, ws):
    me = "[Customer_ID],[@[Customer_ID]],[Timestamp]"
    find = lambda c: f"XLOOKUP([@[Customer_ID]],tblCust[Customer_ID],tblCust[{c}])"
    ramp = lambda x, n: f"pt{n}*MEDIAN(0,1,({x}-lo{n})/(hi{n}-lo{n}))"
    step = lambda x, n: f"IF({x}<lo{n},0,pt{n}*MEDIAN(0,1,({x}-lo{n}+1)/(hi{n}-lo{n}+1)))"
    for n, f, fmt in [
        # Mean and deviation without the current row, from the stored sums (so one big amount cannot hide itself)
        ("Z_Score", f'=LET(s,--([@Status]="Success"),x,[@Amount],n,{find("Payments")}-s,a,{find("Sum_Amount")}-s*x,q,{find("Sum_Squares")}-s*x^2,'
                    'm,a/n,(x-m)/SQRT((q-n*m^2)/(n-1)))', "0.0"),
        ("Above_IQR", f"=--([@Amount]>{find('IQR_Limit')})", "0"),
        ("Txns_1h", f'=COUNTIFS({me},">="&[@Timestamp]-1/24,[Timestamp],"<="&[@Timestamp])', "0"),
        ("Failed_24h", f'=COUNTIFS({me},">="&[@Timestamp]-1,[Timestamp],"<="&[@Timestamp],[Status],"Failed")', "0"),
        ("Speed_Kmh", '=IF([@[Km_From_Previous]]=0,0,[@[Km_From_Previous]]/MAX([@[Hours_Since_Previous]],1/60))', "#,##0"),
        ("City_Visits", "=COUNTIFS([Customer_ID],[@[Customer_ID]],[City],[@City])", "0"),
        ("P_Amount", f"=IF([@[Above_IQR]]=1,{ramp('[@[Z_Score]]', 'Amount')},0)", "0"),
        ("P_Velocity", f"={step('[@[Txns_1h]]', 'Velocity')}", "0"),
        ("P_Failures", f"={step('[@[Failed_24h]]', 'Failures')}", "0"),
        ("P_Travel", f"={ramp('[@[Speed_Kmh]]', 'Travel')}", "0"),
        ("P_Night", f"=IF(AND([@Hour]<NightEnd,{find('Night_Share')}<NightOwl),ptNight,0)", "0"),
        ("P_City", "=IF(AND([@City]<>[@[Home_City]],[@[City_Visits]]<=RareVisits),ptCity,0)", "0"),
        ("Score", "=MIN(100,ROUND(SUM(" + ",".join(f"[@[{c}]]" for c in COLS) + "),0))", "0"),
        ("Class", '=IFS([@Score]>=HighFrom,"High priority",[@Score]>=ReviewFrom,"Review",TRUE,"Normal")', None),
        ("Flagged", '=--([@Score]>=ReviewFrom)', "0"),
        ("Why", "=TEXTJOIN(\", \",TRUE," + ",".join(x for x in [
            'IF([@[P_Amount]]>0,"amount "&TEXT([@[Z_Score]],"0.0")&" SD above normal","")',
            'IF([@[P_Velocity]]>0,[@[Txns_1h]]&" in one hour","")', 'IF([@[P_Failures]]>0,[@[Failed_24h]]&" failed in 24 h","")',
            'IF([@[P_Travel]]>0,TEXT([@[Km_From_Previous]],"#,##0")&" km too fast","")', 'IF([@[P_Night]]>0,"night","")',
            'IF([@[P_City]]>0,"rare city","")']) + ")", None),
        ("Known_Fraud", f"=COUNTIFS(tblKnown[Txn_ID],[@[Txn_ID]])", "0")]:
        k.calc_column(lo, n, f, fmt)
    ws.Columns("A:AE").ColumnWidth = 12
    ws.Columns("C").ColumnWidth = 16
    ws.Columns("AD").ColumnWidth = 48
    k.badges(lo.ListColumns("Class").DataBodyRange, {"High priority": "bad", "Review": "warn"})
    k.freeze(ws, "B2")


def investigation(ws):
    k.section(ws, "N4", "Decision log (the first rows are examples)")
    k.grid(ws, 5, 14, [["Txn_ID", "Decision", "Note", "Date"]])
    lo = ws.ListObjects.Add(1, ws.Range("N5:Q45"), None, 1)
    lo.Name = "tblLog"
    lo.TableStyle = "TableStyleLight1"
    k.style(lo.HeaderRowRange, bold=True, fill="#E9EDF2")
    body = lo.DataBodyRange
    k.style(body, color="#0000FF", fill="#FFF9DB")
    lo.ListColumns("Decision").DataBodyRange.Validation.Add(3, 1, 1, "In review,Cleared,Confirmed fraud,Escalated")
    lo.ListColumns("Date").DataBodyRange.NumberFormat = "dd-mmm-yy"
    k._log = lo
    k.section(ws, "B4", "Queue")
    k.header(ws, 5, 2, ["No.", "Transaction", "Customer", "Time", "Amount, ₹", "City", "Channel", "Score", "Class", "Why it was flagged", "Status"], 20)
    want = ["Txn_ID", "Customer_ID", "Timestamp", "Amount", "City", "Channel", "Score", "Class", "Why"]
    k.put(ws, "C6", f"=LET(t,CHOOSE({{1,2,3,4,5,6,7,8,9}},{','.join(f'{T}[{c}]' for c in want)}),f,FILTER(t,{T}[Flagged]=1),SORT(f,{{7,4}},{{-1,-1}}))")
    ws.Range("B6:B405").Formula2 = '=IF(C6="","",ROW()-5)'
    ws.Range("L6:L405").Formula2 = '=IF(C6="","",XLOOKUP(C6,tblLog[Txn_ID],tblLog[Decision],"Open"))'
    ws.Range("E6:E405").NumberFormat = "dd-mmm-yy hh:mm"
    ws.Range("F6:F405").NumberFormat = "#,##0"
    k.badges(ws.Range("J6:J405"), {"High priority": "bad", "Review": "warn"})
    k.badges(ws.Range("L6:L405"), {"Confirmed fraud": "bad", "Escalated": "bad", "In review": "info", "Cleared": "good"})
    k.bars(ws.Range("I6:I405"), ORANGE, 100)
    k.freeze(ws, "D6")
    k.app.Calculate()
    ids = [r[0] for r in ws.Range("C6:C12").Value]      # example decisions on the first cases
    notes = [("Confirmed fraud", "Customer did not make this payment"), ("Confirmed fraud", "Same pattern as the case above"), ("Escalated", "Card blocked, waiting for the bank"),
             ("In review", "Called the customer, no answer yet"), ("Cleared", "Customer confirmed the purchase")]
    for i, (t, (d, n)) in enumerate(zip(ids, notes), 1):
        body.Rows(i).Value = ((t, d, n, None),)
        body.Cells(i, 4).Formula = "=DATE(2026,12,31)"


def model_test(ws):
    K, S = f"{T}[Known_Fraud]", f"{T}[Score]"
    k.section(ws, "B4", "At the current threshold")
    k.grid(ws, 5, 2, [[None, "Planted fraud", "Genuine"], ["Flagged", f'=COUNTIFS({K},1,{S},">="&ReviewFrom)', f'=COUNTIFS({K},0,{S},">="&ReviewFrom)'],
                      ["Not flagged", f'=COUNTIFS({K},1,{S},"<"&ReviewFrom)', f'=COUNTIFS({K},0,{S},"<"&ReviewFrom)']])
    k.style(ws.Range("B5:D5"), bold=True, fill="#E9EDF2")
    k.grid(ws, 5, 6, [["Precision", "=C6/(C6+D6)", "of the flagged transactions, how many were planted"], ["Recall", "=C6/(C6+C7)", "of the planted transactions, how many were flagged"],
                      ["False alarms", "=D6/(D6+D7)", "of the genuine transactions, how many were flagged"]])
    k.style(ws.Range("G5:G7"), fmt="0.0%", bold=True)
    k.style(ws.Range("H5:H7"), color=MUTED, size=9)
    k.section(ws, "B10", "If the threshold were different")
    k.header(ws, 11, 2, ["Flag from score", "Flagged", "Precision", "Recall", "F1", "Reviews per fraud found"])
    for i, t in enumerate(range(10, 101, 10)):
        r = 12 + i
        k.grid(ws, r, 2, [[t, f'=COUNTIFS({S},">="&B{r})', f'=IFERROR(COUNTIFS({S},">="&B{r},{K},1)/C{r},0)', f'=COUNTIFS({S},">="&B{r},{K},1)/SUM({K})',
                           f"=IFERROR(2*D{r}*E{r}/(D{r}+E{r}),0)", f"=IFERROR(1/D{r},0)"]])
    ws.Range("D12:E21").NumberFormat = "0%"
    ws.Range("F12:F21").NumberFormat = "0.00"
    ws.Range("G12:G21").NumberFormat = "0.0"
    k.rule(ws.Range("B12:G21"), "=$B12=ReviewFrom", fill="#FFF0CC", bold=True)
    k.section(ws, "B24", "What gets caught, and what does not")
    k.header(ws, 25, 2, ["Planted pattern", "Transactions", "Flagged", "Recall", "Average score", "Incidents", "Incidents caught", "Share caught"])
    for i, n in enumerate(["Amount spike", "Card testing", "Impossible travel", "Account takeover", "Quiet misuse"]):
        r = 26 + i
        ids = f"FILTER(tblKnown[Txn_ID],tblKnown[Scenario]=B{r})"
        k.grid(ws, r, 2, [[n, f"=COUNTIFS(tblKnown[Scenario],B{r})", f"=SUM(--(XLOOKUP({ids},{T}[Txn_ID],{S})>=ReviewFrom))", f"=D{r}/C{r}", f"=AVERAGE(XLOOKUP({ids},{T}[Txn_ID],{S}))",
                           f"=ROWS(UNIQUE(XLOOKUP({ids},{T}[Txn_ID],{T}[Customer_ID])))",
                           f"=LET(i,{ids},c,XLOOKUP(i,{T}[Txn_ID],{T}[Customer_ID]),s,XLOOKUP(i,{T}[Txn_ID],{S}),IF(MAX(s)<ReviewFrom,0,ROWS(UNIQUE(FILTER(c,s>=ReviewFrom)))))", f"=H{r}/G{r}"]])
    k.grid(ws, 31, 2, [["All patterns", "=SUM(C26:C30)", "=SUM(D26:D30)", "=D31/C31", None, "=SUM(G26:G30)", "=SUM(H26:H30)", "=H31/G31"]])
    k.style(ws.Range("B31:I31"), bold=True)
    ws.Range("I26:I31,E31").NumberFormat = "0%"
    k.bars(ws.Range("I26:I30"), BLUE, 1)
    k.put(ws, "B32", "An incident is one attack on one customer. The first transactions of a burst cannot look unusual yet, so incidents are the fairer measure.", color=MUTED, size=9)
    ws.Range("E26:E30").NumberFormat = "0%"
    ws.Range("F26:F30").NumberFormat = "0"
    k.bars(ws.Range("E26:E30"), BLUE, 1)
    k.section(ws, "B34", "Each rule on its own")
    k.header(ws, 35, 2, ["Rule", "Times it fired", "On planted fraud", "Precision", "Fired on planted share"])
    for i, (n, c) in enumerate(zip(RULES, COLS)):
        r = 36 + i
        k.grid(ws, r, 2, [[n, f'=COUNTIFS({T}[{c}],">0")', f'=COUNTIFS({T}[{c}],">0",{K},1)', f"=IFERROR(D{r}/C{r},0)", f"=D{r}/SUM({K})"]])
    ws.Range("E36:F41").NumberFormat = "0%"
    k.put(ws, "B43", "The data is synthetic and the planted patterns resemble the rules, so real-world results would be weaker. Points were set by judgement. The high-priority cut-off was chosen with the table above.", color=MUTED, size=9)


def case_file(ws):
    k.put(ws, "B4", "Transaction ID", bold=True)
    k.input(ws, "C4", "=Investigation!C8", "CaseID")
    k.put(ws, "D4", '=IF(ISNUMBER(MATCH(CaseID,tblTx[Txn_ID],0)),"","Not found")', color="#B3261E", bold=True)
    g = lambda c: f"=XLOOKUP(CaseID,{T}[Txn_ID],{T}[{c}])"
    cust = lambda c: f"=XLOOKUP(XLOOKUP(CaseID,{T}[Txn_ID],{T}[Customer_ID]),tblCust[Customer_ID],tblCust[{c}])"
    k.section(ws, "B6", "The transaction")
    for i, (a, f, fmt) in enumerate([("Customer", g("Customer_ID"), None), ("Time", g("Timestamp"), "dd-mmm-yyyy hh:mm"), ("Amount", g("Amount"), INR), ("City", g("City"), None),
                                     ("Channel", g("Channel"), None), ("Merchant", g("Merchant"), None), ("Result", g("Status"), None)], 7):
        k.put(ws, f"B{i}", a)
        k.put(ws, f"C{i}", f, fmt, align="r")
    k.section(ws, "B15", "Normal for this customer")
    for i, (a, f, fmt) in enumerate([("Average payment", cust("Mean"), INR), ("Standard deviation", cust("Std_Dev"), INR), ("IQR limit", cust("IQR_Limit"), INR),
                                     ("Home city", cust("Home_City"), None), ("Segment", cust("Segment"), None)], 16):
        k.put(ws, f"B{i}", a)
        k.put(ws, f"C{i}", f, fmt, align="r")
    k.section(ws, "B23", "Why it scored this way")
    k.header(ws, 24, 2, ["Rule", "Measured", "Points", "Reading"], 20)
    M = [("Unusual amount", "Z_Score", "0.0", '=TEXT(C25,"0.0")&" standard deviations from the customer\'s mean"'), ("Transactions in one hour", "Txns_1h", "0", '=C26&" by this customer in 60 minutes"'),
         ("Failed in 24 hours", "Failed_24h", "0", '=C27&" failed attempts"'), ("Travel speed, km per hour", "Speed_Kmh", "#,##0", '=TEXT(XLOOKUP(CaseID,tblTx[Txn_ID],tblTx[Km_From_Previous]),"#,##0")&" km since the previous transaction"'),
         ("Hour of the day", "Hour", "0", '=TEXT(XLOOKUP(CaseID,tblTx[Txn_ID],tblTx[Timestamp]),"hh:mm")'), ("Payments in this city", "City_Visits", "0", '=C30&" in the whole period"')]
    for i, ((a, m, f, why), p) in enumerate(zip(M, COLS), 25):
        k.put(ws, f"B{i}", a)
        k.put(ws, f"C{i}", g(m), f)
        k.put(ws, f"D{i}", g(p), "0", bold=True)
        k.put(ws, f"E{i}", why, color=MUTED)
    k.bars(ws.Range("D25:D30"), ORANGE, 50)
    k.put(ws, "B31", "Risk score", bold=True)
    k.put(ws, "D31", g("Score"), "0", bold=True)
    k.put(ws, "E31", g("Class"), bold=True)
    k.badges(ws.Range("E31"), {"High priority": "bad", "Review": "warn", "Normal": "good"})
    k.section(ws, "G6", "This customer's transactions around the same time")
    k.header(ws, 7, 7, ["Transaction", "Time", "Amount, ₹", "City", "Channel", "Result", "Score"], 20)
    k.put(ws, "G8", f'=LET(c,C7,t,CHOOSE({{1,2,3,4,5,6,7}},{T}[Txn_ID],{T}[Timestamp],{T}[Amount],{T}[City],{T}[Channel],{T}[Status],{T}[Score]),f,FILTER(t,{T}[Customer_ID]=c),'
                    'n,MATCH(CaseID,INDEX(f,,1),0),s,MAX(1,MIN(n-7,ROWS(f)-11)),INDEX(f,SEQUENCE(12,,s),SEQUENCE(1,7)))')
    ws.Range("H8:H19").NumberFormat = "dd-mmm hh:mm"
    ws.Range("I8:I19").NumberFormat = "#,##0"
    k.rule(ws.Range("G8:M19"), "=$G8=CaseID", fill="#FBDADA", bold=True)
    k.app.Calculate()
    k.chart(ws, COLUMN, "G21:M33", "Amounts of these twelve transactions, ₹", [dict(name="Amount", x=ws.Range("G8:G19"), y=ws.Range("I8:I19"), color=BLUE)], legend=False, fmt="#,##0")


def pivots(ws):
    cache = k.wb.PivotCaches().Create(1, T)
    k.section(ws, "B4", "Flagged by month and class")
    p1 = k.pivot(None, ws, "B7", "pvtMonth", ["Month"], [("Txn_ID", "Transactions", -4112, "0")], cols=["Class"], cache=cache)
    p1.PivotFields("Class").PivotItems("Normal").Visible = False
    p1.PivotFields("Month").NumberFormat = "mmm-yy"
    k.section(ws, "H4", "Flagged by hour")
    p2 = k.pivot(None, ws, "H7", "pvtHour", ["Hour"], [("Flagged", "Flagged transactions", -4157, "0")], cache=cache)
    for p in (p1, p2):
        p.ColumnGrand = p.RowGrand = False
    return p1, p2


def dashboard(ws, test, pts):
    S = f"{T}[Class]"
    cards = [("B4:E6", "Transactions checked", f"=ROWS({T}[Txn_ID])", "#,##0", '=ROWS(tblCust[Customer_ID])&" customers, Jul to Dec 2026"', INK),
             ("F4:I6", "Flagged for review", f"=SUM({T}[Flagged])", "0", f'=TEXT(AVERAGE({T}[Flagged]),"0.0%")&" of all transactions"', INK),
             ("J4:M6", "High priority", f'=COUNTIFS({S},"High priority")', "0", '="score of "&HighFrom&" or more"', "#B3261E"),
             ("N4:Q6", "Money in flagged payments", f'=SUMIFS({T}[Amount],{T}[Flagged],1,{T}[Status],"Success")', INR_CRORE, "successful payments only", "#B3261E"),
             ("R4:U6", "Cases still open", '=COUNTIFS(Investigation!L6:L405,"Open")', "0", '=COUNTA(tblLog[Decision])&" decided or in progress"', INK),
             ("V4:Y6", "Planted incidents caught", "=Model_Test!I31", "0%", '=TEXT(Model_Test!G5,"0%")&" of flags were right (test)"', INK)]
    for c in cards:
        k.card(ws, *c)
    for r in (3, 7, 22, 38):
        ws.Rows(r).RowHeight = 8

    k.panel(ws, "B8:Y21")
    k.heading(ws, "B8", "Top of the investigation queue")
    sp = [("B", "C"), ("D", "E"), ("F", "G"), ("H", "I"), ("J", "K"), ("L", "M"), ("N", "N"), ("O", "P"), ("Q", "W"), ("X", "Y")]
    k.cells(ws, 9, sp, ["Transaction", "Customer", "Time", "Amount, ₹", "City", "Channel", "Score", "Class", "Why it was flagged", "Status"], color=MUTED, size=9, bold=True)
    for i in range(12):
        k.cells(ws, 10 + i, sp, [f"=Investigation!{c}{6 + i}" for c in "CDEFGHIJKL"], size=9)
    ws.Range("F10:G21").NumberFormat = "dd-mmm hh:mm"
    ws.Range("H10:I21").NumberFormat = "#,##0"
    ws.Range("F9:G21,N9:P21,X9:Y21").HorizontalAlignment = -4108
    ws.Range("J9:K21").IndentLevel = 1
    ws.Range("Q9:W21").ShrinkToFit = True
    k.badges(ws.Range("O10:P21"), {"High priority": "bad", "Review": "warn"})
    k.badges(ws.Range("X10:Y21"), {"Confirmed fraud": "bad", "Escalated": "bad", "In review": "info", "Cleared": "good"})

    k.panel(ws, "B23:Y37")
    ws.Rows("24:37").RowHeight = 19
    k.heading(ws, "B23", "When suspicious activity happens", "The filters act on the two charts in this panel", "I23")
    k.slicer(list(pts), "Channel", ws, "B24:D30")
    k.slicer(list(pts), "Segment", ws, "B31:D36")
    k.pivot_chart(ws, STACKED_COLUMN, "E24:N37", "Flagged transactions by month", pts[0], [RED, YELLOW], "0", legend=True, gap=50)
    k.pivot_chart(ws, COLUMN, "O24:Y37", "Flagged transactions by hour of the day", pts[1], [BLUE], "0", legend=False, gap=30)

    k.panel(ws, "B39:M53")
    R = test.Range
    k.chart(ws, LINE_MARKERS, "B39:M53", "Choosing the threshold: precision and recall by score", [
        dict(name="Precision", x=R("B12:B21"), y=R("D12:D21"), color=BLUE), dict(name="Recall", x=R("B12:B21"), y=R("E12:E21"), color=ORANGE)], fmt="0%", hi=1, lo=0, xtitle="Flag transactions from this score")
    k.panel(ws, "N39:Y53")
    k.chart(ws, BAR, "N39:Y51", "Share of planted incidents caught, by pattern", [dict(name="Caught", x=R("B26:B30"), y=R("I26:I30"), color=BLUE, labels="0%")], legend=False, gap=50, lo=0, hi=None)
    k.put(ws, "N52", "Quiet misuse looks like ordinary spending, so these rules miss it.", color=MUTED, size=9).IndentLevel = 1
    k.put(ws, "N53", "All data is synthetic. Expect weaker results on real transactions.", color=MUTED, size=9).IndentLevel = 1


try:
    build()
    bad = k.errors()
    print("error cells:", bad[:20] or "none")
    for name, area in (("Dashboard", "A1:Z54"), ("Case_File", "A1:N34"), ("Model_Test", "A1:L43")):
        k.page(k.wb.Worksheets(name), area, landscape=name == "Case_File")
        k.png(k.wb.Worksheets(name), os.path.join(ROOT, "docs", name.lower() + ".png"))
    k.finish("Dashboard")
    sys.exit(1 if bad else 0)
except Exception:
    k.close()
    raise
