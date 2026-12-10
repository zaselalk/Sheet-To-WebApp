import io
import zipfile
from pathlib import Path

from app import formula as fx
from app.excel_engine import detect_macros, parse_workbook

SAMPLES = Path(__file__).resolve().parents[2] / "samples"


def parse_sample(name):
    return parse_workbook((SAMPLES / name).read_bytes(), name)


def test_chained_formulas_evaluate():
    ctx = {
        "by_letter": {"E": 10, "F": 24.99, "H": "=E2*F2", "I": "=ROUND(H2*0.1,2)"},
        "formulas_by_letter": {"H": "=E2*F2", "I": "=ROUND(H2*0.1,2)"},
        "base_row": 2, "current_excel_row": 2, "current_table": "Orders", "tables": {},
    }
    assert fx.evaluate("=H2+I2", ctx) == fx.evaluate("=E2*F2", ctx) + fx.evaluate("=ROUND(H2*0.1,2)", ctx)
    assert fx.evaluate("=ROUND(H2*0.1,2)", ctx) == 24.99


def test_if_and_arithmetic():
    ctx = {"by_letter": {"F": 0, "G": 25}, "formulas_by_letter": {},
           "base_row": 2, "current_excel_row": 2, "current_table": "T", "tables": {}}
    assert fx.evaluate('=IF(F2<=G2,"Low Stock","OK")', ctx) == "Low Stock"


def test_macro_detection():
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr("xl/vbaProject.bin", b"fake")
        z.writestr("[Content_Types].xml", "<x/>")
    assert detect_macros(buf.getvalue())
    assert detect_macros((SAMPLES / "01_inventory.xlsx").read_bytes()) == []


def test_inventory_sample():
    p = parse_sample("01_inventory.xlsx")
    sheets = {s["sheet_name"]: s for s in p["sheets"]}
    assert p["macro_detected"] is False
    assert sheets["Lists"]["suggested_include"] is False  # dropdown source sheet
    products = sheets["Products"]
    cols = {c["name"]: c for c in products["columns"]}
    assert cols["category"]["type"] == "enum"
    assert cols["category"]["dropdown_values"] == ["Electronics", "Office", "Tools", "Furniture"]
    assert cols["product_id"]["is_pk"] is True
    assert cols["stock_value"]["is_calculated"] is True
    assert products["rows"][0]["stock_value"] == 3498.6
    assert products["rows"][1]["stock_status"] == "Low Stock"
    assert any(r["from_column"] == "supplier_id" and r["to_table"] == "suppliers"
               for r in p["relationships"])


def test_sales_sample_totals_row_excluded_and_vlookup():
    p = parse_sample("02_sales.xlsx")
    orders = next(s for s in p["sheets"] if s["sheet_name"] == "Orders")
    assert orders["row_count"] == 5  # TOTAL row excluded
    first = orders["rows"][0]
    assert first["customer_name"] == "Contoso Retail"  # VLOOKUP evaluated
    assert first["tax"] == 24.99
    assert first["grand_total"] == 274.89
    cols = {c["name"]: c for c in orders["columns"]}
    assert cols["status"]["type"] == "enum"
    assert any(r["from_column"] == "customer_id" for r in p["relationships"])


def test_messy_sample_header_detection():
    p = parse_sample("03_messy_realworld.xlsx")
    emp = next(s for s in p["sheets"] if s["sheet_name"] == "Employees")
    assert emp["header_row"] == 4
    assert emp["row_count"] == 5  # blank row + TOTAL row excluded
    cols = {c["name"]: c for c in emp["columns"]}
    assert cols["Salary"]["type"] == "integer"  # numeric strings inferred
    assert any(r["from_column"] == "lead_emp_id" for r in p["relationships"])


def _ctx(by_letter, formulas=None, tables=None):
    return {"by_letter": by_letter, "formulas_by_letter": formulas or {},
            "base_row": 2, "current_excel_row": 2, "current_table": "T",
            "tables": tables or {}}


def test_year_month_text_on_excel_serial():
    # 41652 is Excel serial for 2014-01-13 (seen in a real dashboard workbook)
    ctx = _ctx({"A": 41652})
    assert fx.evaluate("=YEAR(A2)", ctx) == 2014
    assert fx.evaluate("=MONTH(A2)", ctx) == 1
    assert fx.evaluate('=TEXT(A2,"mmm")', ctx) == "Jan"


def test_countif_and_sumif():
    rows = [{"by_letter": {"D": v}, "excel_row": i + 2, "formulas_by_letter": {}}
            for i, v in enumerate(["Paid", "Pending", "Paid", "Paid"])]
    ctx = _ctx({"P": "Paid"}, tables={"T": rows})
    assert fx.evaluate('=COUNTIF($D$2:$D$5,P2)', ctx) == 3
    num_rows = [{"by_letter": {"H": v}, "excel_row": i + 2, "formulas_by_letter": {}}
                for i, v in enumerate([10, 30, 45, 29])]
    ctx2 = _ctx({}, tables={"T": num_rows})
    assert fx.evaluate('=COUNTIF($H$2:$H$5,"<30")', ctx2) == 2


def test_self_referential_range_terminates():
    # Regression: range resolution used to reset recursion depth, so a
    # formula aggregating a range containing INDEX/MATCH formulas looped
    # forever (RecursionError on a real project-tracker template).
    rows = [
        {"by_letter": {"A": "x", "B": "=INDEX($B$2:$B$3,MATCH($A2,$A$2:$A$3,0))"},
         "excel_row": 2, "formulas_by_letter": {"B": "=INDEX($B$2:$B$3,MATCH($A2,$A$2:$A$3,0))"}},
        {"by_letter": {"A": "y", "B": 7}, "excel_row": 3, "formulas_by_letter": {}},
    ]
    ctx = _ctx({"A": "x", "B": "=INDEX($B$2:$B$3,MATCH($A2,$A$2:$A$3,0))"},
               formulas={"B": "=INDEX($B$2:$B$3,MATCH($A2,$A$2:$A$3,0))"},
               tables={"T": rows})
    result = fx.evaluate("=SUM(B2:B3)", ctx)  # must terminate, whatever it returns
    assert result is None or isinstance(result, (int, float))


def test_range_aggregates():
    # Regression: aggregate regex used to match only "MAX(" leaving the
    # argument tail dangling -> SyntaxError -> None for every range aggregate.
    rows = [{"by_letter": {"F": v}, "excel_row": i + 4, "formulas_by_letter": {}}
            for i, v in enumerate([19500, 10000, 23000])]
    ctx = _ctx({"F": 19500}, tables={"T": rows})
    assert fx.evaluate("=MAX(F4:F6)", ctx) == 23000
    assert fx.evaluate("=SUM(F4:F6)", ctx) == 52500
    # bounded ranges must respect row limits, not aggregate the whole column
    assert fx.evaluate("=SUM(F4:F5)", ctx) == 29500
    assert fx.evaluate("=AVERAGE(F5:F6)", ctx) == 16500
    assert fx.evaluate("=AVERAGE(F4:F6)", ctx) == 17500
    assert fx.evaluate("=COUNT(F4:F6)", ctx) == 3


def test_iferror_fallback_with_unsupported_inner():
    ctx = _ctx({"A": 5})
    assert fx.evaluate("=IFERROR(NETWORKDAYS(A2,A2),-1)", ctx) == -1
    assert fx.evaluate("=IFERROR(A2*2,-1)", ctx) == 10
    assert fx.evaluate("=MIN(1,MAX(0,A2-3))", ctx) == 1
    assert fx.evaluate("=N(A2)+1", ctx) == 6


def test_countifs():
    rows = [{"by_letter": {"D": d, "E": s}, "excel_row": i + 2, "formulas_by_letter": {}}
            for i, (d, s) in enumerate([("Paid", "Web"), ("Paid", "Store"),
                                        ("Pending", "Web"), ("Paid", "Web")])]
    ctx = _ctx({}, tables={"T": rows})
    assert fx.evaluate('=COUNTIFS($D$2:$D$5,"Paid",$E$2:$E$5,"Web")', ctx) == 2


def test_text_date_math_functions():
    ctx = _ctx({"A": "Hello World", "B": "2026-01-31"})
    assert fx.evaluate("=LEFT(A2,5)", ctx) == "Hello"
    assert fx.evaluate("=RIGHT(A2,5)", ctx) == "World"
    assert fx.evaluate("=MID(A2,7,5)", ctx) == "World"
    assert fx.evaluate("=LEN(A2)", ctx) == 11
    assert fx.evaluate("=UPPER(A2)", ctx) == "HELLO WORLD"
    assert fx.evaluate("=EDATE(B2,1)", ctx) == "2026-02-28"
    assert fx.evaluate("=EOMONTH(B2,0)", ctx) == "2026-01-31"
    assert fx.evaluate('=NETWORKDAYS("2026-01-05","2026-01-09")', ctx) == 5
    assert fx.evaluate("=ROUNDUP(1.21,1)", ctx) == 1.3
    assert fx.evaluate("=ROUNDDOWN(1.29,1)", ctx) == 1.2
    assert fx.evaluate("=MOD(7,3)", ctx) == 1
    assert abs(fx.evaluate("=LOG(1000)", ctx) - 3.0) < 1e-9
    assert abs(fx.evaluate("=NORM.S.INV(0.975)", ctx) - 1.96) < 0.01
    assert fx.evaluate('=DATEDIF("2020-01-15","2023-03-20","Y")', ctx) == 3
    assert fx.evaluate('=DATEDIF("2020-01-15","2023-03-20","M")', ctx) == 38
    assert fx.evaluate('=DATEDIF("2020-01-15","2023-03-20","MD")', ctx) == 5


def test_offset_and_defined_name():
    from openpyxl import Workbook
    from openpyxl.workbook.defined_name import DefinedName
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["id", "val", "calc"])
    ws.append([1, 10, "=OFFSET(B2,1,0)"])
    ws.append([2, 20, "=SUM(MyRange)"])
    ws.append([3, 30, None])
    wb.defined_names["MyRange"] = DefinedName(name="MyRange", attr_text="Data!$B$2:$B$4")
    parsed = _parse_wb(wb)
    sheet = parsed["sheets"][0]
    assert sheet["rows"][0]["calc"] == 20
    assert sheet["rows"][1]["calc"] == 60


def test_structured_references():
    from openpyxl import Workbook
    from openpyxl.worksheet.table import Table
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["id", "amount", "label", "total"])
    ws.append([1, 10, "x", "=SUM(SalesTable[amount])"])
    ws.append([2, 20, "y", "=SalesTable[@[amount]]"])
    ws.append([3, 30, "z", None])
    ws.add_table(Table(displayName="SalesTable", ref="A1:D4"))
    parsed = _parse_wb(wb)
    sheet = parsed["sheets"][0]
    assert sheet["rows"][0]["total"] == 60
    assert sheet["rows"][1]["total"] == 20


def test_split_proposal_and_composite_key():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.append(["Client Name", "Client Region", "Industry", "Project Name", "Start Date", "Contract Value"])
    for i in range(8):
        ws.append(["Acme", "EU", "Retail", f"P{i + 1}", f"2026-0{i + 1}-01", 100 * (i + 1)])
    for i in range(4):
        ws.append(["Globex", "US", "Tech", f"P{i + 9}", f"2026-{i + 1:02d}-01", 50 * (i + 1)])
    parsed = _parse_wb(wb)
    assert parsed["split_proposals"]
    prop = parsed["split_proposals"][0]
    assert prop["key_column"] == "Client Name"
    assert prop["descriptor_columns"] == ["Client Region", "Industry"]
    assert prop["entity_table"] == "client"
    assert prop["estimated_rows"] == 2


def test_dropdown_links_only_to_key_columns():
    # projects.Owner and tasks.Owner share the same people dropdown; neither
    # is a key, so neither links to the other — both link to team.Name (PK).
    from app.excel_engine import suggest_relationships

    def col(name, pk=False, ctype="text", dropdown=None):
        return {"name": name, "is_pk": pk, "type": ctype,
                "dropdown_values": dropdown or [], "formula": None, "letter": name[0].upper()}

    people = ["Ada", "Bo"]
    sheets = [
        {"table_name": "team", "sheet_name": "Team", "suggested_include": True,
         "columns": [col("Name", pk=True)],
         "rows": [{"Name": "Ada"}, {"Name": "Bo"}]},
        {"table_name": "projects", "sheet_name": "Projects", "suggested_include": True,
         "columns": [col("Project ID", pk=True), col("Owner", ctype="enum", dropdown=people)],
         "rows": [{"Project ID": 1, "Owner": "Ada"}, {"Project ID": 2, "Owner": "Ada"},
                  {"Project ID": 3, "Owner": "Bo"}]},
        {"table_name": "tasks", "sheet_name": "Tasks", "suggested_include": True,
         "columns": [col("Task ID", pk=True), col("Project ID"),
                     col("Owner", ctype="enum", dropdown=people)],
         "rows": [{"Task ID": 1, "Project ID": 1, "Owner": "Bo"},
                  {"Task ID": 2, "Project ID": 2, "Owner": "Ada"},
                  {"Task ID": 3, "Project ID": 3, "Owner": "Bo"},
                  {"Task ID": 4, "Project ID": 1, "Owner": "Ada"}]},
    ]
    rels = {(r["from_table"], r["from_column"], r["to_table"], r["to_column"])
            for r in suggest_relationships(sheets)}
    assert ("projects", "Owner", "team", "Name") in rels
    assert ("tasks", "Owner", "team", "Name") in rels
    assert ("tasks", "Project ID", "projects", "Project ID") in rels
    assert not any(r[1] == "Owner" and r[3] == "Owner" for r in rels)


def test_sumproduct_textjoin_rank_and_conditional_aggs():
    rows = [
        {"by_letter": {"A": "x", "B": 2, "C": 10}, "excel_row": 2, "formulas_by_letter": {}},
        {"by_letter": {"A": "y", "B": 3, "C": 20}, "excel_row": 3, "formulas_by_letter": {}},
        {"by_letter": {"A": "x", "B": 4, "C": 30}, "excel_row": 4, "formulas_by_letter": {}},
    ]
    ctx = _ctx({}, tables={"T": rows})
    assert fx.evaluate("=SUMPRODUCT(B2:B4,C2:C4)", ctx) == 2 * 10 + 3 * 20 + 4 * 30
    assert fx.evaluate('=TEXTJOIN(", ",TRUE,A2:A4)', ctx) == "x, y, x"
    assert fx.evaluate("=RANK.EQ(20,C2:C4)", ctx) == 2
    assert fx.evaluate('=AVERAGEIF(A2:A4,"x",C2:C4)', ctx) == 20
    assert fx.evaluate('=MAXIFS(C2:C4,A2:A4,"x")', ctx) == 30
    assert fx.evaluate("=LARGE(C2:C4,2)", ctx) == 20
    assert fx.evaluate("=PERCENTILE.INC(C2:C4,0.5)", ctx) == 20
    assert fx.evaluate("=VAR.S(C2:C4)", ctx) == 100


def test_dynamic_arrays_filter_unique_sort_spill():
    rows = [
        {"by_letter": {"A": "x", "B": 30}, "excel_row": 2, "formulas_by_letter": {}},
        {"by_letter": {"A": "y", "B": 10}, "excel_row": 3, "formulas_by_letter": {}},
        {"by_letter": {"A": "x", "B": 20}, "excel_row": 4, "formulas_by_letter": {}},
        {"by_letter": {"A": "x", "B": 20}, "excel_row": 5, "formulas_by_letter": {}},
    ]
    ctx = _ctx({}, tables={"T": rows})
    # FILTER with a range-comparison include: only the two x-rows with B>=20.. all x rows (3)
    assert fx.evaluate('=FILTER(A2:A5,A2:A5="x")', ctx) == ["x", "x", "x"]
    assert fx.evaluate('=FILTER(B2:B5,B2:B5>=20)', ctx) == [30, 20, 20]
    # UNIQUE keeps first-seen order; exactly-once drops repeats
    assert fx.evaluate("=UNIQUE(A2:A5)", ctx) == ["x", "y"]
    assert fx.evaluate("=UNIQUE(A2:A5,FALSE,TRUE)", ctx) == ["y"]
    # SORT ascending / descending by the single column
    assert fx.evaluate("=SORT(B2:B5)", ctx) == [10, 20, 20, 30]
    assert fx.evaluate("=SORT(B2:B5,1,-1)", ctx) == [30, 20, 20, 10]
    # SEQUENCE / TAKE / DROP / TRANSPOSE / array constants
    assert fx.evaluate("=SEQUENCE(3)", ctx) == [1, 2, 3]
    assert fx.evaluate("=SEQUENCE(3,1,10,5)", ctx) == [10, 15, 20]
    assert fx.evaluate("=TAKE(B2:B5,2)", ctx) == [30, 10]
    assert fx.evaluate("=DROP(B2:B5,2)", ctx) == [20, 20]
    assert fx.evaluate("=SUM({1,2,3})", ctx) == 6
    # Spill reference to an anchor cell holding a FILTER formula
    rows2 = [
        {"by_letter": {"A": 5, "B": 7}, "excel_row": 2,
         "formulas_by_letter": {"C": "=FILTER(A2:B2,A2:B2>0)"}},
    ]
    ctx2 = _ctx({}, tables={"T": rows2})
    ctx2["formulas_by_letter"] = {"C": "=FILTER(A2:B2,A2:B2>0)", "D": "=SUM(C2#)"}
    assert fx.evaluate("=SUM(C2#)", ctx2) == 12
    # first_scalar: a lone spill-formula cell shows its top-left value
    assert fx.first_scalar(fx.evaluate("=FILTER(B2:B5,B2:B5>=20)", ctx)) == 30
    # Implicit intersection picks the current-row element of a range
    ctx3 = _ctx({}, tables={"T": rows})
    ctx3["current_excel_row"] = 3
    ctx3["base_row"] = 3
    assert fx.evaluate("=@B2:B5", ctx3) == 10
    # Elementwise binop inside an aggregate
    assert fx.evaluate("=SUM(B2:B5*2)", ctx) == 2 * (30 + 10 + 20 + 20)


def test_serial_date_column_conversion():
    import io as _io
    from openpyxl import Workbook as _WB
    wb = _WB()
    ws = wb.active
    ws.append(["Order Date", "Amount"])
    ws.append([41652, 10])
    ws.append([41653, 20])
    ws.append(["05-02-2014", 30])  # DD-MM-YYYY text in same column (real-file pattern)
    buf = _io.BytesIO()
    wb.save(buf)
    parsed = parse_workbook(buf.getvalue(), "serial.xlsx")
    sheet = parsed["sheets"][0]
    col = next(c for c in sheet["columns"] if c["name"] == "Order Date")
    assert col["type"] == "date"
    assert sheet["rows"][0]["Order Date"] == "2014-01-13"
    assert sheet["rows"][2]["Order Date"] == "2014-02-05"


def _parse_wb(wb):
    import io as _io
    buf = _io.BytesIO()
    wb.save(buf)
    return parse_workbook(buf.getvalue(), "test.xlsx")


def test_group_header_flattening_merged_and_unmerged():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Merged"
    ws.merge_cells("A1:B1")
    ws.merge_cells("C1:D1")
    ws["A1"] = "Identity"
    ws["C1"] = "Financial"
    ws.append(["First Name", "Last Name", "Amount", "Tax"])
    ws.append(["Ada", "Lim", 10, 1])
    ws2 = wb.create_sheet("Plain")
    ws2.append(["Identity", None, "Money", None])
    ws2.append(["First Name", "Last Name", "Amount", "Tax"])
    ws2.append(["Ada", "Lim", 10, 1])
    parsed = _parse_wb(wb)
    merged = next(s for s in parsed["sheets"] if s["sheet_name"] == "Merged")
    plain = next(s for s in parsed["sheets"] if s["sheet_name"] == "Plain")
    expected = ["Identity: First Name", "Identity: Last Name", "Financial: Amount", "Financial: Tax"]
    assert [c["name"] for c in merged["columns"]] == expected
    assert [c["name"] for c in plain["columns"]] == [
        "Identity: First Name", "Identity: Last Name", "Money: Amount", "Money: Tax"]


def test_notes_sheet_classified_and_excluded_by_default():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["id", "value"])
    ws.append([1, 10])
    ws2 = wb.create_sheet("Description")
    ws2.append(["This dataset contains monthly sales records collected from retail stores across the region."])
    ws2.append(["Records were exported from the legacy point-of-sale system and may contain late-arriving entries."])
    ws2.append(["Please contact the analytics team before republishing derived figures externally."])
    parsed = _parse_wb(wb)
    desc = next(s for s in parsed["sheets"] if s["sheet_name"] == "Description")
    assert desc["classification"] == "notes"
    assert desc["suggested_include"] is False
    data = next(s for s in parsed["sheets"] if s["sheet_name"] == "Data")
    assert data["classification"] == "data"
    assert data["suggested_include"] is True


def test_hidden_subtotal_footnote_rows_excluded_and_hidden_column_flagged():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["id", "val", "note", "helper"])
    ws.append([1, 10, "a", "h1"])
    ws.append([2, 20, "b", "h2"])
    ws.append([3, 30, "c", "h3"])
    ws.append(["Subtotal", "=SUM(B2:B4)", None, None])
    ws.append(["All figures are unaudited and may be revised in the next quarterly publication cycle.", None, None, None])
    ws.row_dimensions[3].hidden = True
    ws.column_dimensions["D"].hidden = True
    parsed = _parse_wb(wb)
    sheet = parsed["sheets"][0]
    assert [r["id"] for r in sheet["rows"]] == [1, 3]
    helper = next(c for c in sheet["columns"] if c["name"] == "helper")
    assert helper["hidden"] is True


def test_vertical_segmentation_splits_on_blank_bands():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Report"
    ws.append(["id", "name"])
    ws.append([1, "a"])
    ws.append([2, "b"])
    ws.append([])
    ws.append([])
    ws.append(["code", "city"])
    ws.append(["X1", "Oslo"])
    ws.append(["X2", "Lima"])
    parsed = _parse_wb(wb)
    assert len(parsed["sheets"]) == 2
    first, second = parsed["sheets"]
    assert first["segment_index"] == 1 and second["segment_index"] == 2
    assert first["range"] == "A1:B3"
    assert [c["name"] for c in first["columns"]] == ["id", "name"]
    assert [c["name"] for c in second["columns"]] == ["code", "city"]
    assert second["row_count"] == 2
    assert first["table_name"] != second["table_name"]


def test_excel_table_blocks_side_by_side():
    from openpyxl import Workbook
    from openpyxl.worksheet.table import Table
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["id", "name", None, "code", "city"])
    ws.append([1, "a", None, "X1", "Oslo"])
    ws.append([2, "b", None, "X2", "Lima"])
    ws.add_table(Table(displayName="PeopleTable", ref="A1:B3"))
    ws.add_table(Table(displayName="CitiesTable", ref="D1:E3"))
    parsed = _parse_wb(wb)
    assert len(parsed["sheets"]) == 2
    assert [c["name"] for c in parsed["sheets"][0]["columns"]] == ["id", "name"]
    assert [c["name"] for c in parsed["sheets"][1]["columns"]] == ["code", "city"]
    assert parsed["sheets"][1]["range"] == "D1:E3"


def test_transposed_form_sheet_classified():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "OrderForm"
    ws.append(["Field", "Value"])
    ws.append(["Customer Name", "Acme Corp"])
    ws.append(["Order Date", "2026-01-15"])
    ws.append(["Quantity Ordered", 12])
    ws.append(["Unit Price", 9.5])
    ws.append(["Delivery City", "Oslo"])
    ws.append(["Priority Level", "High"])
    parsed = _parse_wb(wb)
    sheet = parsed["sheets"][0]
    assert sheet["classification"] == "form"
    # converted: labels become columns, values become the single record
    assert sheet["suggested_include"] is True
    assert sheet["row_count"] == 1
    assert [c["name"] for c in sheet["columns"]] == [
        "Customer Name", "Order Date", "Quantity Ordered",
        "Unit Price", "Delivery City", "Priority Level"]
    assert sheet["rows"][0]["Quantity Ordered"] == 12
    assert sheet["rows"][0]["Customer Name"] == "Acme Corp"


def test_horizontal_split_on_blank_column():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["id", "name", None, "code", "city"])
    ws.append([1, "a", None, "X1", "Oslo"])
    ws.append([2, "b", None, "X2", "Lima"])
    parsed = _parse_wb(wb)
    assert len(parsed["sheets"]) == 2
    assert [c["name"] for c in parsed["sheets"][0]["columns"]] == ["id", "name"]
    assert [c["name"] for c in parsed["sheets"][1]["columns"]] == ["code", "city"]
    assert parsed["sheets"][1]["range"] == "D1:E3"


def test_section_and_repeated_header_rows_excluded():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["id", "val", "note"])
    ws.append([1, 10, "a"])
    ws.append(["id", "val", "note"])  # repeated header mid-sheet
    ws.append(["SECTION A", None, None])
    ws.append([2, 20, "b"])
    parsed = _parse_wb(wb)
    sheet = parsed["sheets"][0]
    assert [r["id"] for r in sheet["rows"]] == [1, 2]


def test_cached_value_fallback_and_unsupported_status():
    # Inject an Excel-style cached <v> next to the first formula only, the
    # way real Excel writes workbook files.
    import io as _io
    import zipfile as _zipfile
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.append(["id", "val"])
    ws.append([1, "=NETWORKDAYS(A2,A2)"])   # unsupported here, cached 42 injected below
    ws.append([2, "=NETWORKDAYS(A3,A3)"])   # unsupported, no cached value
    ws.append([3, "=A4*2"])                 # evaluated normally -> 6
    buf = _io.BytesIO()
    wb.save(buf)
    zin = _zipfile.ZipFile(_io.BytesIO(buf.getvalue()))
    items = {n: zin.read(n) for n in zin.namelist()}
    zin.close()
    xml = items["xl/worksheets/sheet1.xml"].decode()
    items["xl/worksheets/sheet1.xml"] = xml.replace("</f>", "</f><v>42</v>", 1).encode()
    out = _io.BytesIO()
    zout = _zipfile.ZipFile(out, "w", _zipfile.ZIP_DEFLATED)
    for name, data in items.items():
        zout.writestr(name, data)
    zout.close()
    parsed = parse_workbook(out.getvalue(), "cache.xlsx")
    sheet = parsed["sheets"][0]
    col = next(c for c in sheet["columns"] if c["name"] == "val")
    assert [r["val"] for r in sheet["rows"]] == [42, None, 6]
    assert col["fallback_cells"] == 1
    assert col["formula_status"] == "unsupported"  # one cell still unresolvable


def test_parse_warnings_report():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.append(["id", "score", "calc"])
    ws.append([1, 10, "=NETWORKDAYS(A2,A2)"])
    ws.append([2, "abc", "=NETWORKDAYS(A3,A3)"])
    ws.append([3, 30, "=NETWORKDAYS(A4,A4)"])
    parsed = _parse_wb(wb)
    codes = {w["code"] for w in parsed["warnings"]}
    assert "low_confidence" in codes
    assert "unsupported_formula" in codes


def test_number_format_date_signal():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.append(["When", "Amount"])
    ws.append([41652, 10])
    ws.append([41653, 20])
    ws["A2"].number_format = "yyyy-mm-dd"
    ws["A3"].number_format = "yyyy-mm-dd"
    parsed = _parse_wb(wb)
    sheet = parsed["sheets"][0]
    col = next(c for c in sheet["columns"] if c["name"] == "When")
    assert col["type"] == "date"
    assert sheet["rows"][0]["When"] == "2014-01-13"


def test_locale_numbers_and_percent_text():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.append(["Amount"])
    ws.append(["1.234,56"])
    ws.append(["2.500,00"])
    ws.append(["750"])
    ws.append(["12%"])
    parsed = _parse_wb(wb)
    sheet = parsed["sheets"][0]
    col = sheet["columns"][0]
    assert col["type"] == "number"
    assert [r["Amount"] for r in sheet["rows"]] == [1234.56, 2500.0, 750.0, 0.12]


def test_boolean_strings_and_confidence_warning():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.append(["id", "active", "score"])
    ws.append([1, "Yes", 10])
    ws.append([2, "No", 20])
    ws.append([3, "Yes", "abc"])
    ws.append([4, "No", 30])
    parsed = _parse_wb(wb)
    sheet = parsed["sheets"][0]
    cols = {c["name"]: c for c in sheet["columns"]}
    assert cols["active"]["type"] == "boolean"
    assert cols["active"]["confidence"] == 1.0
    assert cols["score"]["confidence"] <= 0.3
    assert cols["score"]["warning"]


def test_ods_values_conversion():
    import io as _io
    from odf.opendocument import OpenDocumentSpreadsheet
    from odf.table import Table, TableCell, TableRow
    from odf.text import P

    doc = OpenDocumentSpreadsheet()
    table = Table(name="Data")
    doc.spreadsheet.addElement(table)
    for row_vals in [("id", "name"), ("1", "a"), ("2", "b")]:
        tr = TableRow()
        for v in row_vals:
            tc = TableCell()
            tc.addElement(P(text=v))
            tr.addElement(tc)
        table.addElement(tr)
    buf = _io.BytesIO()
    doc.save(buf)
    parsed = parse_workbook(buf.getvalue(), "sample.ods")
    sheet = parsed["sheets"][0]
    assert [r["id"] for r in sheet["rows"]] == [1, 2]
    assert any(w["code"] == "legacy_format_values_only" for w in parsed["warnings"])


def test_csv_encoding_and_delimiter_sniffing():
    raw = "id;name;amount\n1;café;1.234,56\n2;thé;750,00\n".encode("latin-1")
    parsed = parse_workbook(raw, "data.csv")
    sheet = parsed["sheets"][0]
    assert [c["name"] for c in sheet["columns"]] == ["id", "name", "amount"]
    assert sheet["rows"][0]["name"] == "café"
    assert sheet["rows"][0]["amount"] == 1234.56
    assert sheet["rows"][1]["amount"] == 750.0


def test_cached_mismatch_counted():
    import io as _io
    import zipfile as _zipfile
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.append(["id", "val"])
    ws.append([1, "=A2*2"])
    ws.append([2, "=A3*2"])
    buf = _io.BytesIO()
    wb.save(buf)
    zin = _zipfile.ZipFile(_io.BytesIO(buf.getvalue()))
    items = {n: zin.read(n) for n in zin.namelist()}
    zin.close()
    xml = items["xl/worksheets/sheet1.xml"].decode()
    items["xl/worksheets/sheet1.xml"] = xml.replace("</f>", "</f><v>999</v>", 1).encode()
    out = _io.BytesIO()
    zout = _zipfile.ZipFile(out, "w", _zipfile.ZIP_DEFLATED)
    for name, data in items.items():
        zout.writestr(name, data)
    zout.close()
    parsed = parse_workbook(out.getvalue(), "mismatch.xlsx")
    sheet = parsed["sheets"][0]
    col = next(c for c in sheet["columns"] if c["name"] == "val")
    assert sheet["rows"][0]["val"] == 2  # evaluator wins over wrong cache
    assert col["cached_mismatches"] == 1
    assert any(w["code"] == "cached_mismatch" for w in parsed["warnings"])
    # Per-cell detail for Review highlighting + aligned Excel values for the
    # "use Excel values (static)" choice (C6).
    assert sheet["mismatch_cells"] == [
        {"row_index": 0, "column": "val", "cached": 999, "evaluated": 2}]
    assert sheet["excel_values"]["val"][0] == 999


def test_previous_row_chain_long():
    # B3=B2*2, B4=B3*2, ... — with row-order memoised evaluation the whole
    # chain resolves exactly; a per-cell recursion cap truncated it at ~6.
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.append(["id", "val"])
    ws.append([1, 10])
    for r in range(3, 15):
        ws.append([r - 1, f"=B{r - 1}*2"])
    parsed = _parse_wb(wb)
    vals = [row["val"] for row in parsed["sheets"][0]["rows"]]
    assert vals[-1] == 10 * 2 ** 12


def test_streaming_path_large_workbook(monkeypatch):
    from openpyxl import Workbook
    from app.excel_engine import _parse_streaming
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Quarterly export", None, None])
    ws.append(["id", "name", "double"])
    for i in range(1, 6):
        ws.append([i, f"n{i}", f"=A{i + 2}*2"])
    buf = io.BytesIO()
    wb.save(buf)
    parsed = _parse_streaming(buf.getvalue(), "big.xlsx", [])
    assert parsed["streaming"] is True
    sheet = parsed["sheets"][0]
    assert sheet["header_row"] == 2
    assert [c["name"] for c in sheet["columns"]] == ["id", "name", "double"]
    assert [r["double"] for r in sheet["rows"]] == [2, 4, 6, 8, 10]
    assert any(w["code"] == "streaming_path" for w in parsed["warnings"])
    # Dispatch: threshold env var routes ordinary parses through streaming.
    monkeypatch.setenv("EXCEL_STREAMING_THRESHOLD_MB", "0")
    routed = parse_workbook(buf.getvalue(), "big.xlsx")
    assert routed["streaming"] is True
    assert routed["sheets"][0]["rows"] == sheet["rows"]


def test_adjacent_side_by_side_offset_headers_split():
    # No blank separator, no Excel Table: main table header at row 3,
    # stats block header at row 2 directly against it (purchase-order style).
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Orders", None, None, None, None, None])
    ws.append([None, None, None, "Metric", "Value", "Count"])
    ws.append(["Order ID", "Customer", "Amount", "sales", 3, 1])
    ws.append([1, "Acme", 10, "sales", 3, 1])
    ws.append([2, "Globex", 20, "sales", 3, 1])
    ws.append([3, "Acme", 30, None, None, None])
    ws.append([4, "Umbrella", 40, None, None, None])
    ws.append([5, "Globex", 50, None, None, None])
    parsed = _parse_wb(wb)
    segs = [s for s in parsed["sheets"] if s["sheet_name"] == "Data"]
    assert len(segs) == 2
    colsets = [{c["name"] for c in s["columns"]} for s in segs]
    assert {"Order ID", "Customer", "Amount"} in colsets
    assert {"Metric", "Value", "Count"} in colsets


def test_adjacent_side_by_side_title_and_shorter_block_split():
    # Same header row, but each block has its own title above and the right
    # block ends several rows before the left one.
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Orders", None, None, "Stats", None])
    ws.append(["Order ID", "Customer", "Amount", "Metric", "Value"])
    ws.append([1, "Acme", 10, "sales", 3])
    ws.append([2, "Globex", 20, "sales", 3])
    ws.append([3, "Acme", 30, "costs", 1])
    ws.append([4, "Umbrella", 40, None, None])
    ws.append([5, "Globex", 50, None, None])
    ws.append([6, "Acme", 60, None, None])
    ws.append([7, "Umbrella", 70, None, None])
    parsed = _parse_wb(wb)
    segs = [s for s in parsed["sheets"] if s["sheet_name"] == "Data"]
    assert len(segs) == 2
    colsets = [{c["name"] for c in s["columns"]} for s in segs]
    assert {"Order ID", "Customer", "Amount"} in colsets
    assert {"Metric", "Value"} in colsets


def test_wide_table_with_group_headers_not_split():
    # Guard against false positives: one table, group titles above headers,
    # all columns populated to the last row — must stay a single segment.
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Wide"
    ws.merge_cells("A1:C1")
    ws.merge_cells("D1:F1")
    ws["A1"] = "Identity"
    ws["D1"] = "Financial"
    ws.append(["First", "Last", "City", "Amount", "Tax", "Total"])
    # append() wrote at row 1 next to merges; rewrite header/data rows explicitly
    ws["A2"], ws["B2"], ws["C2"] = "First", "Last", "City"
    ws["D2"], ws["E2"], ws["F2"] = "Amount", "Tax", "Total"
    for i in range(4):
        ws.append([f"F{i}", f"L{i}", "Town", 10 + i, 1, 11 + i])
    parsed = _parse_wb(wb)
    segs = [s for s in parsed["sheets"] if s["sheet_name"] == "Wide"]
    assert len(segs) == 1
    assert [c["name"] for c in segs[0]["columns"]] == [
        "Identity: First", "Identity: Last", "Identity: City",
        "Financial: Amount", "Financial: Tax", "Financial: Total"]
