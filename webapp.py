import io
import tempfile
from pathlib import Path

from flask import (
    Flask,
    abort,
    jsonify,
    redirect,
    render_template,
    request,
    send_file,
    url_for,
)

import bhraman_db
import bs_calendar
from bhraman_gui import (
    DEFAULT_TEMPLATE,
    DEFAULT_WORKBOOK,
    TravelRecord,
    _display,
    append_new_record,
    generate_document,
    load_allowance_rates,
    load_records,
    update_existing_record,
)

WORKSPACE = Path(__file__).resolve().parent
app = Flask(__name__)

REQUIRED = (
    "Name",
    "कार्यालय",
    "मिति",
    "दर्जा",
    "भ्रमण गर्ने स्थान",
    "भ्रमण गर्ने उदेश्य",
    "भ्रमण गर्ने अवधिः देखि",
    "भ्रमण गर्ने अवधिः सम्म",
)


def to_float(val):
    try:
        return float(val)
    except (ValueError, TypeError):
        return 0.0


def add_bs_days(y, m, d, n):
    yy, mm, dd = y, m, d + n
    while dd > 0:
        ln = bs_calendar.MONTH_LENGTHS[yy][mm - 1]
        if dd <= ln:
            break
        dd -= ln
        mm += 1
        if mm > 12:
            mm = 1
            yy += 1
    while dd < 1:
        mm -= 1
        if mm < 1:
            mm = 12
            yy -= 1
        dd += bs_calendar.MONTH_LENGTHS[yy][mm - 1]
    return yy, mm, dd


def stay_merged_text(deki, samm):
    if not deki or not samm:
        return ""
    try:
        dy, dm, dd = (int(x) for x in deki.split("/"))
        sy, sm, sd = (int(x) for x in samm.split("/"))
    except ValueError:
        return ""
    s1 = add_bs_days(dy, dm, dd, 1)
    e1 = add_bs_days(sy, sm, sd, -1)
    return (
        "मिति "
        + f"{s1[0]}/{s1[1]:02d}/{s1[2]:02d}"
        + " देखि "
        + f"{e1[0]}/{e1[1]:02d}/{e1[2]:02d}"
        + " सम्म कार्यक्रम"
    )


def stay_days_count(deki, samm):
    if not deki or not samm:
        return ""
    try:
        dy, dm, dd = (int(x) for x in deki.split("/"))
        sy, sm, sd = (int(x) for x in samm.split("/"))
    except ValueError:
        return ""
    s1 = add_bs_days(dy, dm, dd, 1)
    e1 = add_bs_days(sy, sm, sd, -1)
    n = bs_total_days(e1[0], e1[1], e1[2]) - bs_total_days(s1[0], s1[1], s1[2]) + 1
    return str(n if n > 0 else 1)


def bs_total_days(y, m, d):
    total = d
    for yy in range(bs_calendar.MIN_YEAR, y):
        total += bs_calendar.year_length(yy)
    for mm in range(1, m):
        total += bs_calendar.month_length(y, mm)
    return total

    n = total_days(e1[0], e1[1], e1[2]) - total_days(s1[0], s1[1], s1[2]) + 1
    return str(n if n > 0 else 1)

PAGES = (
    {
        "key": "order",
        "title": "Page 1 · भ्रमण आदेश",
        "subtitle": "कर्मचारी र भ्रमणको विवरण",
        "fields": (
            ("चिठ्ठी चलानी नं", "संख्या:", "text"),
            ("मिति", "मिति:", "date"),
            ("संकेत नं", "कर्मचारी संकेत नं:-", "combo"),
            ("Name", "भ्रमण गर्ने पदारिकारी वा कर्मचारीको नामः–", "combo"),
            ("दर्जा", "पद:-", "select"),
            ("कार्यालय", "कार्यालयः-", "combo"),
            ("भ्रमण गर्ने स्थान", "भ्रमण गर्ने स्थान (विदेश भए मुलुक र सहर खुलाउने):-", "office"),
            ("भ्रमण गर्ने उदेश्य", "भ्रमण गर्ने उदेश्य:-", "textarea"),
            ("भ्रमण गर्ने अवधिः देखि", "भ्रमण गर्ने अवधि: देखि", "date"),
            ("भ्रमण गर्ने अवधिः सम्म", "भ्रमण गर्ने अवधि: सम्म", "date"),
            ("भ्रमण गर्ने साधन", "भ्रमण गर्ने साधन:-", "combo"),
        ),
    },
    {
        "key": "report",
        "title": "Page 2 · भ्रमण प्रतिवेदन",
        "subtitle": "ख, ग, घ, ङ विवरण",
        "fields": (
            ("प्रतिवेदन ख.१.", "ख. सम्पादित मुख्य काम: १", "textarea"),
            ("प्रतिवेदन ख.२.", "ख. सम्पादित मुख्य काम: २", "textarea"),
            ("प्रतिवेदन ख.३.", "ख. सम्पादित मुख्य काम: ३", "textarea"),
            ("प्रतिवेदन ग.१.", "ग. सिकाइ तथा उपलब्धि: १", "textarea"),
            ("प्रतिवेदन ग.२.", "ग. सिकाइ तथा उपलब्धि: २", "textarea"),
            ("प्रतिवेदन ग.३.", "ग. सिकाइ तथा उपलब्धि: ३", "textarea"),
            ("प्रतिवेदन ध.१.", "घ. सारांश तथा सुझाव: १", "textarea"),
            ("प्रतिवेदन ध.२.", "घ. सारांश तथा सुझाव: २", "textarea"),
            ("प्रतिवेदन ङ.१.", "ङ. संलग्न कागजात: १", "textarea"),
            ("प्रतिवेदन ङ.२.", "ङ. संलग्न कागजात: २", "textarea"),
            ("प्रतिवेदन मिति", "प्रतिवेदन मिति:", "date"),
        ),
    },
    {
        "key": "bill",
        "title": "Page 3 · भ्रमण खर्च बिल",
        "subtitle": "दैनिक तथा भ्रमण खर्च",
        "fields": (
            ("ठेगाना", "कर्मचारीको स्थायी ठेगाना:", "combo"),
            ("प्रस्थान स्थान", "प्रस्थान स्थान:", "combo"),
            ("पहुँच स्थान", "पहुँच स्थान:", "combo"),
            ("पहुँच मिति", "पहुँच मिति:", "date"),
            ("भ्रमण साधन", "भ्रमण साधन:", "combo"),
            ("जाने भाडा", "जाने भाडा:", "number"),
            ("दैनिक भत्‍ता दिन", "दैनिक भत्ता दिन:", "number"),
            ("दर", "दर:", "number"),
            ("फुटकर खर्च", "फुटकर खर्च (प्रति लेग):", "number"),
            ("फुटकर विवरण", "फुटकर विवरण:", "combo"),
            ("प्रस्थान मिति", "प्रस्थान मिति:", "date"),
            ("होटल बास दर", "होटल बास दर:", "number"),
            ("कैफियत", "कैफियत:", "text"),
            ("बस्ने देखी", "बस्ने मिति देखि:", "date"),
            ("बस्ने सम्म", "बस्ने मिति सम्म:", "date"),
            ("बस्ने दिन", "बस्ने दिन:", "number"),
            ("स्टे अवधि देखि", "स्टे मिति देखि:", "date"),
            ("स्टे अवधि सम्म", "स्टे मिति सम्म:", "date"),
            ("स्टे दिन", "स्टे दिन:", "number"),
            ("फर्कने पहुँच स्थान", "फर्कने पहुँच स्थान:", "combo"),
            ("फर्कने पहुँच मिति", "फर्कने पहुँच मिति:", "date"),
            ("फर्कने भ्रमण साधन", "फर्कने भ्रमण साधन:", "combo"),
            ("फर्कने भाडा", "फर्कने भाडा:", "number"),
            ("फर्किने जम्मा दिन", "फर्किने जम्मा दिन:", "number"),
            ("चिठ्ठी चलानी नं", "चिठ्ठी चलानी नं:", "text"),
            ("चिठ्ठी चलानी मिति", "चिठ्ठी चलानी मिति:", "date"),
        ),
    },
)


def _records():
    path = Path(app.config["WORKBOOK"])
    if not path.is_file():
        return []
    return load_records(path)


def _used_values(records):
    used = {}
    for record in records:
        for header, indexes in record.header_indexes.items():
            key = str(header)
            for index in indexes:
                if index < len(record.values):
                    text = _display(record.values[index])
                    if text:
                        used.setdefault(key, set()).add(text)
    return {key: sorted(values) for key, values in used.items()}


def _ranks(records):
    ranks = set(bhraman_db.DEFAULT_RATES)
    try:
        ranks.update(load_allowance_rates(Path(app.config["WORKBOOK"])))
    except Exception:
        pass
    for record in records:
        value = _display(record.get("दर्जा"))
        if value:
            ranks.add(value)
    return sorted(ranks)


def _combined_used(used):
    groups = {
        "ख": ["प्रतिवेदन ख.१.", "प्रतिवेदन ख.२.", "प्रतिवेदन ख.३."],
        "ग": ["प्रतिवेदन ग.१.", "प्रतिवेदन ग.२.", "प्रतिवेदन ग.३."],
        "घ": ["प्रतिवेदन ध.१.", "प्रतिवेदन ध.२."],
        "ङ": ["प्रतिवेदन ङ.१.", "प्रतिवेदन ङ.२."],
    }
    for heads in groups.values():
        merged = []
        for head in heads:
            merged.extend(used.get(head, []))
        merged = sorted(set(merged))
        for head in heads:
            used[head] = merged
    return used


def _context():
    records = _records()
    used = _combined_used(_used_values(records))
    return {
        "records": records,
        "used": used,
        "ranks": _ranks(records),
        "offices": [office[2] for office in bhraman_db.get_offices()],
        "users": bhraman_db.get_users(),
        "rates": bhraman_db.DEFAULT_RATES,
        "bs_lengths": bs_calendar.MONTH_LENGTHS,
    }


@app.route("/")
def index():
    records = _records()
    query = request.args.get("q", "").strip()
    if query:
        needle = query.casefold()
        records = [
            record
            for record in records
            if needle in " ".join(_display(item) for item in record.values).casefold()
        ]
    return render_template("index.html", records=records, query=query, pages=PAGES)


@app.route("/new", methods=["GET", "POST"])
def new_record():
    if request.method == "POST":
        fields = {key: value for key, value in request.form.items() if key in _all_headers()}
        missing = [field for field in REQUIRED if not fields.get(field, "").strip()]
        if missing:
            context = _context()
            return render_template(
                "form.html",
                pages=PAGES,
                values=fields,
                error=f"Complete the required fields: {', '.join(missing)}",
                **context,
            ), 400
        try:
            row = append_new_record(Path(app.config["WORKBOOK"]), fields)
        except Exception as exc:
            context = _context()
            return render_template(
                "form.html", pages=PAGES, values=fields, error=str(exc), **context
            ), 400
        return redirect(url_for("index", added=row))
    return render_template("form.html", pages=PAGES, values={}, record=None, **_context())


@app.route("/edit/<int:row>", methods=["GET", "POST"])
def edit_record(row):
    record = next((item for item in _records() if item.excel_row == row), None)
    if record is None:
        abort(404)
    if request.method == "POST":
        fields = {key: value for key, value in request.form.items() if key in _all_headers()}
        missing = [field for field in REQUIRED if not fields.get(field, "").strip()]
        if missing:
            context = _context()
            return render_template(
                "form.html",
                pages=PAGES,
                values=fields,
                record=record,
                error=f"Complete the required fields: {', '.join(missing)}",
                **context,
            ), 400
        try:
            update_existing_record(Path(app.config["WORKBOOK"]), row, fields)
        except Exception as exc:
            context = _context()
            return render_template(
                "form.html", pages=PAGES, values=fields, record=record, error=str(exc), **context
            ), 400
        return redirect(url_for("index", saved=row))
    values = {header: _display(record.get(header)) for header in _all_headers()}
    # Add bill-summary col2 computed values
    deki = values.get("भ्रमण गर्ने अवधिः देखि", "")
    samm = values.get("भ्रमण गर्ने अवधिः सम्म", "")
    values["स्टे अवधि देखि"] = ""
    values["स्टे अवधि सम्म"] = ""
    values["स्टे दिन"] = ""
    values["col9_daily_allowance_amount"] = ""
    values["col15_grand_total"] = ""
    values["bs_col2_r1"] = ""
    values["bs_col2_r2"] = ""
    values["bs_col2_r4"] = ""
    values["bs_col2_r5"] = ""
    if deki and samm:
        try:
            dy, dm, dd = (int(x) for x in deki.split("/"))
            sy, sm, sd = (int(x) for x in samm.split("/"))
            s1 = add_bs_days(dy, dm, dd, 1)
            e1 = add_bs_days(sy, sm, sd, -1)
            values["स्टे अवधि देखि"] = f"{s1[0]}/{s1[1]:02d}/{s1[2]:02d}"
            values["स्टे अवधि सम्म"] = f"{e1[0]}/{e1[1]:02d}/{e1[2]:02d}"
            n = bs_total_days(e1[0], e1[1], e1[2]) - bs_total_days(s1[0], s1[1], s1[2]) + 1
            values["स्टे दिन"] = str(n if n > 0 else 1)
        except ValueError:
            pass
    # Compute bill-summary col2 values from total-row (R4 of main table)
    outbound_fare = to_float(values.get("जाने भाडा", ""))
    rate = to_float(values.get("दर", ""))
    daily_days = to_float(values.get("दैनिक भत्‍ता दिन", ""))
    total_incidental = 0.0
    try:
        raw_vals = record.values
        for idx in record.header_indexes.get("फुटकर खर्च", []):
            if idx < len(raw_vals):
                v = _display(raw_vals[idx])
                if v.strip():
                    total_incidental += to_float(v)
    except Exception:
        pass
    stay_idx = record.header_indexes.get("बस्ने दैनिक जम्मा", [])
    stay_amount = to_float(record.values[stay_idx[0]]) if stay_idx and stay_idx[0] < len(record.values) else 0.0
    return_fare = to_float(values.get("फर्कने भाडा", ""))
    return_days = to_float(values.get("फर्किने जम्मा दिन", ""))
    return_allowance = return_days * rate

    # Read pre-computed column totals from Excel (header_indexes keys "6", "9", "14", "15")
    def _col_total(key):
        idxs = record.header_indexes.get(key, [])
        if idxs and idxs[0] < len(record.values):
            return to_float(record.values[idxs[0]])
        return None

    col6_total = _col_total("6")
    col9_total = _col_total("9")
    col14_total = _col_total("14")
    col15_total = _col_total("15")

    # Fall back to computation if pre-computed values not available
    if col6_total is None:
        col6_total = outbound_fare + return_fare
    if col9_total is None:
        col9_total = daily_days * rate + stay_amount + return_allowance
    if col14_total is None:
        col14_total = total_incidental
    if col15_total is None:
        col15_total = outbound_fare + col9_total + col14_total + return_fare

    values["bs_col2_r1"] = f"{col6_total:g}/-"
    values["bs_col2_r2"] = f"{col9_total:g}/-"
    values["bs_col2_r4"] = f"{col14_total:g}/-"
    values["bs_col2_r5"] = f"{col15_total:g}/-"
    values["col15_grand_total"] = values["bs_col2_r5"]
    return render_template(
        "form.html", pages=PAGES, values=values, record=record, **_context()
    )


@app.route("/generate/<int:row>")
def generate(row):
    record = next((item for item in _records() if item.excel_row == row), None)
    if record is None:
        abort(404)
    template = Path(app.config["TEMPLATE"])
    if not template.is_file():
        abort(400, "Word template not found.")
    temp = tempfile.NamedTemporaryFile(suffix=".docx", delete=False)
    temp.close()
    try:
        generate_document(record, template, Path(temp.name))
    except Exception:
        Path(temp.name).unlink(missing_ok=True)
        raise
    name = f"{_display(record.get('Name'))}_{_display(record.get('भ्रमण गर्ने स्थान'))}_bhraman.docx"
    return send_file(
        temp.name, as_attachment=True, download_name=name, mimetype="application/octet-stream"
    )


@app.route("/print")
def print_records():
    rows = [
        int(part)
        for part in request.args.get("rows", "").split(",")
        if part.strip().isdigit()
    ]
    if not rows:
        row = request.args.get("row", "")
        if row.isdigit():
            rows = [int(row)]
    records = [record for record in _records() if record.excel_row in rows]
    docs = []
    for record in records:
        d = {header: _display(record.get(header)) for header in _all_headers()}
        deki = d.get("भ्रमण गर्ने अवधिः देखि", "")
        samm = d.get("भ्रमण गर्ने अवधिः सम्म", "")
        d["स्टे अवधि देखि"] = ""
        d["स्टे अवधि सम्म"] = ""
        d["स्टे दिन"] = ""
        d["col9_daily_allowance_amount"] = ""
        d["col15_grand_total"] = ""
        if deki and samm:
            try:
                dy, dm, dd = (int(x) for x in deki.split("/"))
                sy, sm, sd = (int(x) for x in samm.split("/"))
                s1 = add_bs_days(dy, dm, dd, 1)
                e1 = add_bs_days(sy, sm, sd, -1)
                d["स्टे अवधि देखि"] = f"{s1[0]}/{s1[1]:02d}/{s1[2]:02d}"
                d["स्टे अवधि सम्म"] = f"{e1[0]}/{e1[1]:02d}/{e1[2]:02d}"
                n = bs_total_days(e1[0], e1[1], e1[2]) - bs_total_days(s1[0], s1[1], s1[2]) + 1
                d["स्टे दिन"] = str(n if n > 0 else 1)
            except ValueError:
                pass
        # Compute col 9 (दैनिक भत्ता जम्मा amount) = दैनिक भत्ता दिन × दर
        daily_days = to_float(d.get("दैनिक भत्‍ता दिन", ""))
        rate = to_float(d.get("दर", ""))
        d["col9_daily_allowance_amount"] = f"{daily_days * rate:g}"
        # Compute bill-summary col2 values from total-row (R4 of main table)
        outbound_fare = to_float(d.get("जाने भाडा", ""))
        # Get all फुटकर खर्च values (outbound row + return row)
        total_incidental = 0.0
        try:
            raw_vals = record.values
            for idx in record.header_indexes.get("फुटकर खर्च", []):
                if idx < len(raw_vals):
                    v = _display(raw_vals[idx])
                    if v.strip():
                        total_incidental += to_float(v)
        except Exception:
            pass
        stay_idx = record.header_indexes.get("बस्ने दैनिक जम्मा", [])
        stay_amount = to_float(record.values[stay_idx[0]]) if stay_idx and stay_idx[0] < len(record.values) else 0.0
        return_fare = to_float(d.get("फर्कने भाडा", ""))
        return_days = to_float(d.get("फर्किने जम्मा दिन", ""))
        return_allowance = return_days * rate

        # Read pre-computed column totals from Excel (header_indexes keys "6", "9", "14", "15")
        def _col_total(key):
            idxs = record.header_indexes.get(key, [])
            if idxs and idxs[0] < len(record.values):
                return to_float(record.values[idxs[0]])
            return None

        col6_total = _col_total("6")
        col9_total = _col_total("9")
        col14_total = _col_total("14")
        col15_total = _col_total("15")

        # Fall back to computation if pre-computed values not available
        if col6_total is None:
            col6_total = outbound_fare + return_fare
        if col9_total is None:
            col9_total = daily_days * rate + stay_amount + return_allowance
        if col14_total is None:
            col14_total = total_incidental
        if col15_total is None:
            col15_total = outbound_fare + col9_total + col14_total + return_fare

        # Bill-summary col2 values (from total-row R4 of main table)
        d["bs_col2_r1"] = f"{col6_total:g}/-"
        d["bs_col2_r2"] = f"{col9_total:g}/-"
        d["bs_col2_r4"] = f"{col14_total:g}/-"
        d["bs_col2_r5"] = f"{col15_total:g}/-"

        d["col15_grand_total"] = d["bs_col2_r5"]
        docs.append(d)
    return render_template(
        "print.html",
        docs=docs,
        autoprint=request.args.get("autoprint") == "1",
        title="Print",
    )


@app.route("/api/today")
def api_today():
    year, month, day = bs_calendar.today_bs()
    return jsonify(year=year, month=month, day=day)


@app.route("/api/month/<int:year>/<int:month>")
def api_month(year, month):
    if year < bs_calendar.MIN_YEAR or year > bs_calendar.MAX_YEAR or not 1 <= month <= 12:
        abort(404)
    return jsonify(
        year=year,
        month=month,
        length=bs_calendar.month_length(year, month),
        first=bs_calendar.first_weekday(year, month),
    )


def _all_headers():
    headers = []
    for page in PAGES:
        for header, _label, _kind in page["fields"]:
            if header not in headers:
                headers.append(header)
    return headers


if __name__ == "__main__":
    bhraman_db.init()
    app.config["WORKBOOK"] = str(DEFAULT_WORKBOOK)
    app.config["TEMPLATE"] = str(DEFAULT_TEMPLATE)
    app.run(debug=True)