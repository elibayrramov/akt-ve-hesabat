"""Hazırlanan sənədlərin jurnalı: saylar və Excel faylı."""
import io

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

KINDS = {"akt": "Akt", "hesab": "Hesab"}
WHAT = {"number": "Nömrə", "date": "Sənədin tarixi", "period": "Xidmət ayı"}


def failed(kind, name, error):
    return with_counts({"kind": kind, "source": name, "output": "", "error": str(error),
                        "changes": [], "kept": [], "stamps": [], "skipped": []})


def with_counts(log):
    changed = [c for c in log["changes"] if c["old"] != c["new"]]
    log["counts"] = {
        "numbers": sum(c["what"] == "number" for c in changed),
        "dates": sum(c["what"] != "number" for c in changed),
        "signs": sum(s["count"] for s in log["stamps"] if not s["seal"]),
        "seals": sum(s["count"] for s in log["stamps"] if s["seal"]),
    }
    return log


def _sheet(ws, widths, header, rows):
    ws.append(header)
    for row in rows:
        ws.append(row)
    for cells in ws.iter_rows():
        for cell in cells:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if isinstance(cell.value, str):
                cell.data_type = "s"  # fayl adı "=" ilə başlasa da düstur olmasın
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2B3FAE")
    for column, width in zip("ABCDEFGHIJKL", widths):
        ws.column_dimensions[column].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def workbook(run):
    summary, details = [], []
    for r in run["results"]:
        for d in r["logs"]:
            c = d["counts"]
            summary.append([
                r["number"], KINDS[d["kind"]], r["company"], d["source"], c["numbers"], c["dates"],
                c["signs"], c["seals"],
                ", ".join(s["label"] for s in d["stamps"]),
                ", ".join(f"{s['label']} ({s['why']})" for s in d["skipped"]),
                f"Xəta: {d['error']}" if d["error"] else "Hazırdır",
            ])
            details += [[r["number"], KINDS[d["kind"]], r["company"], WHAT[x["what"]], x["old"], x["new"],
                         "Dəyişib" if x["old"] != x["new"] else "Eyni qalıb"] for x in d["changes"]]
            details += [[r["number"], KINDS[d["kind"]], r["company"], "Müqavilə tarixi", k, k, "Toxunulmayıb"]
                        for k in d["kept"]]
    wb = Workbook()
    wb.active.title = "Sənədlər"
    _sheet(wb.active, [10, 9, 26, 34, 12, 12, 10, 10, 38, 44, 24],
           ["Yeni №", "Növ", "Şirkət", "Fayl", "Dəyişən nömrə", "Dəyişən tarix", "İmza", "Möhür",
            "Vurulub", "Vurulmayıb", "Nəticə"], summary)
    _sheet(wb.create_sheet("Dəyişikliklər"), [10, 9, 26, 20, 30, 30, 16],
           ["Yeni №", "Növ", "Şirkət", "Nə", "Əvvəl", "Sonra", "Vəziyyət"], details)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf
