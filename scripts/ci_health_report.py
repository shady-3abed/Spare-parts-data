#!/usr/bin/env python3
"""CI Health Report for Spare-parts-data:
- #1 Drift report vs previous committed website_data.json
- #6 Oscillation detector (A -> B -> A across HEAD~1 -> HEAD -> current)
- #7 Code coverage report (New SAP / Vendor-SAP only / No code)
Writes Markdown summary to $GITHUB_STEP_SUMMARY (if set) and stdout.
"""
import json, os, subprocess, sys
from pathlib import Path


def load_git_json(rev: str, path: str = "website_data.json"):
    try:
        out = subprocess.check_output(
            ["git", "show", f"{rev}:{path}"],
            stderr=subprocess.DEVNULL,
            text=True,
        )
        return json.loads(out)
    except Exception:
        return None


def item_key(it: dict) -> str:
    ns = str(it.get("newsap") or "").strip().lower()
    if ns:
        return f"newsap:{ns}"
    nm = str(it.get("name") or "").strip().lower()
    vd = str(it.get("vendor") or "").strip().lower()
    if nm or vd:
        return f"nv:{nm}|{vd}"
    return ""


def index_catalog(data: dict) -> dict:
    idx = {}
    for it in (data or {}).get("catalog", []):
        k = item_key(it)
        if k and k not in idx:
            idx[k] = it
    return idx


def code_coverage(catalog: list) -> dict:
    total = len(catalog)
    with_newsap = 0
    vendor_only = 0
    no_code = 0
    for it in catalog:
        ns = str(it.get("newsap") or "").strip()
        vd = str(it.get("vendor") or "").strip()
        sp = str(it.get("sap") or "").strip()
        if ns:
            with_newsap += 1
        elif vd or sp:
            vendor_only += 1
        else:
            no_code += 1
    pct = lambda n: round((n / total) * 100, 1) if total else 0.0
    return {
        "total": total,
        "newsap": with_newsap,
        "newsap_pct": pct(with_newsap),
        "vendor_only": vendor_only,
        "vendor_only_pct": pct(vendor_only),
        "no_code": no_code,
        "no_code_pct": pct(no_code),
    }


def main():
    cur_path = Path("website_data.json")
    if not cur_path.exists():
        print("website_data.json not found — skipping CI health report.")
        return 0

    cur_data = json.loads(cur_path.read_text(encoding="utf-8"))
    prev_data = load_git_json("HEAD")
    prev2_data = load_git_json("HEAD~1")

    cur_cat = cur_data.get("catalog", [])
    cur_idx = index_catalog(cur_data)
    prev_idx = index_catalog(prev_data) if prev_data else {}
    prev2_idx = index_catalog(prev2_data) if prev2_data else {}

    cov = code_coverage(cur_cat)
    prev_cov = code_coverage(prev_data.get("catalog", [])) if prev_data else None

    added = [k for k in cur_idx if k not in prev_idx] if prev_data else []
    removed = [k for k in prev_idx if k not in cur_idx] if prev_data else []
    stock_changed = []
    if prev_data:
        for k, it in cur_idx.items():
            if k in prev_idx:
                s_old = prev_idx[k].get("stock")
                s_new = it.get("stock")
                if s_old != s_new:
                    stock_changed.append((it.get("name", k), s_old, s_new))

    oscillating = []
    if prev_data and prev2_data:
        for k, it in cur_idx.items():
            if k in prev_idx and k in prev2_idx:
                for fld in ("stock", "ext", "min"):
                    s0 = prev2_idx[k].get(fld)
                    s1 = prev_idx[k].get(fld)
                    s2 = it.get(fld)
                    if s0 != s1 and s2 == s0:
                        oscillating.append((f"{it.get('name', k)} [{fld}]", s0, s1, s2))

    lines = [
        "## 📊 تقرير صحة البيانات والانحراف (CI Health Report)",
        "",
        f"- **تاريخ البيانات:** `{cur_data.get('generated', '—')}`",
        f"- **بصمة الورك بوك (`workbook_sha256`):** `{str(cur_data.get('workbook_sha256') or '—')[:16]}`",
        f"- **إجمالي الأصناف:** {cov['total']}",
        "",
        "### 1) تغطية الأكواد (Code Coverage)",
        f"- **New SAP:** {cov['newsap']} ({cov['newsap_pct']}%)" + (f" (السابق: {prev_cov['newsap_pct']}%)" if prev_cov else ""),
        f"- **كود مورد / SAP قديم فقط:** {cov['vendor_only']} ({cov['vendor_only_pct']}%)",
        f"- **بدون أي كود:** {cov['no_code']} ({cov['no_code_pct']}%)",
        "",
        "### 2) تقرير الانحراف مقارنة بآخر نسخة منشورة (Drift)",
        f"- أصناف جديدة: **{len(added)}** | أصناف محذوفة: **{len(removed)}** | أصناف تغيّر رصيدها: **{len(stock_changed)}**",
    ]

    if stock_changed:
        lines.append("")
        lines.append("| الصنف | الرصيد السابق | الرصيد الجديد |")
        lines.append("|---|---:|---:|")
        for nm, s_old, s_new in stock_changed[:20]:
            lines.append(f"| {nm} | {s_old} | {s_new} |")
        if len(stock_changed) > 20:
            lines.append("")
            lines.append(f"_... و{len(stock_changed) - 20} أصناف أخرى تغيّر رصيدها._")

    lines.append("")
    lines.append("### 3) كشف الأصناف المتأرجحة (Oscillation A -> B -> A)")
    if oscillating:
        lines.append(f"⚠️ **تنبيه:** تم رصد **{len(oscillating)}** صنف رجعت قيمته ذهابًا وإيابًا بين آخر تشغيلين (احتمال سباق أو تضارب overrides):")
        for nm, s0, s1, s2 in oscillating[:15]:
            lines.append(f"- **{nm}**: `{s0}` -> `{s1}` -> `{s2}`")
    else:
        lines.append("✅ لا توجد أصناف متأرجحة بين آخر تشغيلين.")

    report_md = "\n".join(lines) + "\n"
    print(report_md)

    summary_file = os.environ.get("GITHUB_STEP_SUMMARY")
    if summary_file:
        with open(summary_file, "a", encoding="utf-8") as sf:
            sf.write(report_md)
    return 0


if __name__ == "__main__":
    sys.exit(main())
