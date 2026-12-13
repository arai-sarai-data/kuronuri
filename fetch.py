"""黒塗り率ランキング：総務省「行政機関情報公開法の施行の状況について」の行政機関別内訳表から、
開示決定等の件数（全部開示・一部開示・不開示）、延長手続、不開示理由を年度ごとに読み取る。"""
import io
import re
import unicodedata
from collections import defaultdict

from lib import oc

INDEX = "https://www.soumu.go.jp/main_sosiki/gyoukan/kanri/jyohokokai/chousa.html"
NUM = r"[\d,]+|－|-|―"


def year_pages():
    pages = oc.anchors(INDEX, r"jyohokokai/.+\.html$")
    out = []
    for u, text, before in pages:
        m = re.search(r"(令和|平成)(元|\d+)年度", unicodedata.normalize("NFKC", text + " " + before[-40:]))
        if m and "施行" in text + before[-60:]:
            y = (1 if m.group(2) == "元" else int(m.group(2))) + (2018 if m.group(1) == "令和" else 1988)
            out.append((y, u))
    # 一覧から見つからない最近の年度は URL の規則（kekka_rXX.html）で補う
    have = {y for y, _ in out}
    import datetime as _dt
    for r in range(5, _dt.date.today().year - 2018):
        if 2018 + r not in have:
            out.append((2018 + r, "https://www.soumu.go.jp/main_sosiki/gyoukan/kanri/jyohokokai/kekka_r%02d.html" % r))
    return sorted(set(out))


def breakdown_file(page):
    """行政機関別内訳表。Excel（機械可読性向上版を優先）があればそれ、なければPDF。"""
    an = oc.anchors(page, r"\.(xlsx?|pdf)$")
    hit = [(u, t) for u, t, b in an if "行政機関別内訳表" in t and "独立行政法人" not in t]
    for pref in (r"機械可読.*\.xlsx?$", r"\.xlsx?$", r"\.pdf$"):
        for u, t in hit:
            if re.search(pref, t + u):
                return u
    return None


def parse_excel(b):
    """Excel版：シートごとに表の種類を見分け、『機関名＋数字の並び』を取り出す。"""
    import pandas as pd
    tables = {"decide": {}, "extend": {}, "reason": {}}
    for sh, raw in pd.read_excel(io.BytesIO(b), sheet_name=None, header=None, dtype=object).items():
        top = unicodedata.normalize("NFKC", str(sh) + " " + " ".join(str(x) for x in raw.iloc[:6].fillna("").values.ravel()))
        sn = unicodedata.normalize("NFKC", str(sh))
        kind = ("extend" if "延長" in sn else "reason" if "不開示理由" in sn else "decide" if "決定" in sn else None)
        if kind is None and not re.search(r"請求|審査|裁決|答申|手数料|照会|内訳|表紙", sn):
            t2 = top[:120]
            kind = "extend" if "延長手続" in t2 else ("reason" if "不開示理由" in t2 else ("decide" if "開示決定等の件数" in t2 else None))
        if not kind:
            continue
        for _, r in raw.iterrows():
            cells = [x for x in r.tolist() if not (isinstance(x, float) and x != x) and str(x).strip() != ""]
            if not cells:
                continue
            name = re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(cells[0])))
            if re.fullmatch(r"[\d.,\-－―]+", name) or re.search(r"行政機関名|件数|区分|期限|年度", name):
                continue
            vals = []
            for x in cells[1:]:
                t = unicodedata.normalize("NFKC", str(x)).replace(",", "").strip()
                if t in ("-", "－", "―"):
                    vals.append(0)
                elif re.fullmatch(r"\d+(\.0)?", t):
                    vals.append(int(float(t)))
            if vals:
                tables[kind].setdefault(name, vals)
    oc.log("Excel", {k: len(v) for k, v in tables.items()})
    return tables


def nums(tokens):
    out = []
    for t in tokens:
        t = t.replace(",", "")
        out.append(0 if t in ("－", "-", "―") else int(t))
    return out


def parse(b):
    """PDFを1行ずつ読み、表ごとに『機関名＋数字の並び』を取り出す。"""
    import pdfplumber
    tables = {"decide": {}, "extend": {}, "reason": {}}
    cur = None
    with pdfplumber.open(io.BytesIO(b)) as pdf:
        for pg in pdf.pages:
            text = unicodedata.normalize("NFKC", pg.extract_text() or "")
            head = text[:300]
            if re.search(r"開示決定等の件数", head) and not re.search(r"開示請求の件数等", head):
                cur = "decide"
            elif "延長手続の状況" in head:
                cur = "extend"
            elif "不開示理由の内訳" in head:
                cur = "reason"
            elif re.search(r"^\s*\d+\s+(審査請求|手数料|開示請求の件数)", head, re.M):
                cur = None
            if not cur:
                continue
            for line in text.splitlines():
                line = line.strip()
                m = re.match(r"^([^\d,－―\-]{2,40}?)\s+((?:(?:%s)\s*)+)$" % NUM, line)
                if not m:
                    continue
                name = re.sub(r"\s+", "", m.group(1))
                if re.search(r"行政機関名|件数|区分|期限", name):
                    continue
                tables[cur][name] = nums(re.findall(NUM, m.group(2)))
    return tables


def year_rows(y, tables):
    rows = {}
    bad = 0
    for name, v in tables["decide"].items():
        # 列：開示決定等の件数, 開示決定(小計), 全部開示, 一部開示, （うち公益裁量開示）, （うち開示実施の申出なし）, 不開示決定
        if len(v) == 7:
            total, sub, full, part, pub, noreq, ref = v
            pub = 0                                   # 「うち」数なので足さない
            ok = (full + part == sub) and (sub + ref == total)
        elif len(v) == 6:
            total, sub, full, part, noreq, ref = v
            pub = 0
            ok = (full + part == sub) and (sub + ref == total)
        else:
            ok = False
        if not ok or total <= 0:
            bad += 1
            continue
        r = {"agency": name, "year": y, "total": total, "full": full, "part": part + pub, "refuse": ref, "noreq": noreq}
        e = tables["extend"].get(name)
        if e and len(e) >= 10 and e[0] == total:
            r["ext10"] = e[4]
            r["tokurei"] = e[7]
            r["over1y"] = e[10] if len(e) >= 11 else None
        z = tables["reason"].get(name)
        if z and len(z) >= 5:
            r["nonexist"] = z[2]
            r["glomar"] = z[3]
        rows[name] = r
    oc.log(y, "読めた機関", len(rows), "検算が合わず除外", bad)
    return rows


def run():
    data = {}
    for y, page in year_pages():
        try:
            u = breakdown_file(page)
        except oc.DataError as e:
            oc.log("skip", y, e)
            continue
        if not u:
            oc.log("内訳表なし", y, page)
            continue
        ext = u.rsplit(".", 1)[-1].lower()
        b = oc.get(u, cache="soumu_%d.%s" % (y, ext))
        rows = year_rows(y, parse_excel(b) if ext.startswith("xls") else parse(b))
        if len(rows) >= 25:
            data[y] = (rows, u, page)
    oc.check(data, "行政機関別内訳表を読めた年度がありません")
    ys = sorted(data)
    last = ys[-1]
    rows, url, page = data[last]
    def rate(a, b):
        return a / b if b else None
    out = []
    for name, r in rows.items():
        if name in ("合計", "計") or r["total"] < 30:
            continue
        hist = [data[y][0].get(name) for y in ys]
        first = next((h for h in hist if h), None)
        k = rate(r["part"] + r["refuse"], r["total"])
        out.append({"agency": name, "kuro": k, "refuse": rate(r["refuse"], r["total"]), "full": rate(r["full"], r["total"]),
                    "ext": rate((r.get("ext10") or 0) + (r.get("tokurei") or 0), r["total"]) if "ext10" in r else None,
                    "tokurei": rate(r.get("tokurei") or 0, r["total"]) if "tokurei" in r else None,
                    "nonexist": r.get("nonexist"), "total": r["total"],
                    "change": (k - rate(first["part"] + first["refuse"], first["total"])) if first and first is not r and first["year"] < last else None,
                    "since": first["year"] if first else None})
    oc.check(len(out) >= 25, "機関が少なすぎます(%d)" % len(out))
    tot = rows.get("合計") or rows.get("計")
    trend = []
    for y in ys:
        t = data[y][0].get("合計") or data[y][0].get("計")
        if t:
            trend.append({"year": "%d年度" % y, "kuro": rate(t["part"] + t["refuse"], t["total"]), "full": rate(t["full"], t["total"]),
                          "refuse": rate(t["refuse"], t["total"]), "total": t["total"]})
    fy = lambda y: "%d年度（%s%d年度）" % (y, "令和", y - 2018) if y >= 2019 else "%d年度" % y
    per = "%s〜%s" % (fy(ys[0]), fy(last))
    meth = ("総務省「行政機関情報公開法の施行の状況について」の資料1（行政機関別内訳表）の数字です。"
            "黒塗り率は（一部開示＋不開示決定）÷開示決定等の件数、不開示率は不開示決定÷開示決定等の件数、"
            "延長率は（法第10条第2項の延長＋第11条の期限の特例）÷開示決定等の件数。開示決定等の件数が30件未満の機関は除いています。"
            "各行の数字は、内訳の合計が総数と一致すること（検算）を確かめたものだけを使っています。")
    meth_en = "From the MIC annual survey on the Information Disclosure Act (per-agency tables). Redaction rate = (partial + refused) / decisions."
    src = [{"name": "行政機関情報公開法の施行の状況について（行政機関別内訳表）", "org": "総務省行政管理局", "url": page, "license": "政府標準利用規約（第2.0版）"},
           {"name": "施行状況調査の結果（過去分）", "org": "総務省", "url": INDEX, "license": "政府標準利用規約（第2.0版）"}]
    cols = [{"key": "agency", "label": "行政機関", "label_en": "Agency"},
            {"key": "kuro", "label": "黒塗り率（一部開示＋不開示）", "label_en": "Redacted or refused", "type": "num", "fmt": "pct", "bar": True},
            {"key": "refuse", "label": "不開示率", "label_en": "Refused", "type": "num", "fmt": "pct"},
            {"key": "ext", "label": "期限延長率", "label_en": "Deadline extended", "type": "num", "fmt": "pct"},
            {"key": "nonexist", "label": "うち『文書不存在』", "label_en": "Document not found", "type": "num"},
            {"key": "total", "label": "開示決定等の件数", "label_en": "Decisions", "type": "num"},
            {"key": "change", "label": "%d年度からの変化（ポイント）" % ys[0], "label_en": "Change since %d" % ys[0], "type": "num", "fmt": "pct"}]
    R = [{"id": "kuro", "tab": "黒塗り率", "tab_en": "Redaction", "title": "全部は見せない割合が高い役所（%s）" % fy(last), "title_en": "Agencies that redact or refuse most",
          "rows": sorted(out, key=lambda r: -(r["kuro"] or 0)), "columns": cols, "method": meth, "method_en": meth_en, "share_label": "agency", "share_value": "kuro"},
         {"id": "refuse", "tab": "不開示率", "tab_en": "Refused", "title": "まったく見せない（不開示）割合が高い役所", "title_en": "Agencies refusing most",
          "rows": sorted(out, key=lambda r: -(r["refuse"] or 0)), "columns": cols, "method": meth, "method_en": meth_en, "share_label": "agency", "share_value": "refuse"},
         {"id": "ext", "tab": "期限延長", "tab_en": "Delays", "title": "回答の期限を延ばす割合が高い役所", "title_en": "Agencies extending deadlines most",
          "rows": sorted([r for r in out if r["ext"] is not None], key=lambda r: -r["ext"]), "columns": cols, "method": meth, "method_en": meth_en,
          "share_label": "agency", "share_value": "ext"},
         {"id": "full", "tab": "全部開示", "tab_en": "Fully open", "title": "全部をそのまま開示する割合が高い役所", "title_en": "Agencies disclosing fully",
          "rows": sorted(out, key=lambda r: -(r["full"] or 0)), "columns": cols, "method": meth, "method_en": meth_en, "share_label": "agency", "share_value": "full"}]
    if len(trend) >= 2:
        R.append({"id": "trend", "tab": "年度の推移", "tab_en": "Over time", "title": "国の行政機関全体の推移", "title_en": "All agencies over time",
                  "rows": trend, "method": meth, "method_en": meth_en, "share_label": "year", "share_value": "kuro",
                  "columns": [{"key": "year", "label": "年度", "label_en": "Year"}, {"key": "kuro", "label": "黒塗り率", "label_en": "Redacted or refused", "type": "num", "fmt": "pct", "bar": True},
                              {"key": "full", "label": "全部開示", "label_en": "Fully open", "type": "num", "fmt": "pct"},
                              {"key": "refuse", "label": "不開示", "label_en": "Refused", "type": "num", "fmt": "pct"},
                              {"key": "total", "label": "開示決定等の件数", "label_en": "Decisions", "type": "num"}]})
    meta = {"data_period": per, "stats": [{"label": "比べた行政機関", "label_en": "Agencies", "value": len(out), "unit": "機関"},
                                          {"label": "読み込んだ年度", "label_en": "Years", "value": len(ys), "unit": "年度"}], "sources": src}
    if tot:
        k = rate(tot["part"] + tot["refuse"], tot["total"])
        mo = rows.get("法務省")
        ex = ""
        if mo and tot["total"] - mo["total"] > 0:
            ex = "（請求の%.0f%%を占める法務省（登記関係が中心）を除くと、全部開示は%.1f%%）" % (
                mo["total"] / tot["total"] * 100, (tot["full"] - mo["full"]) / (tot["total"] - mo["total"]) * 100)
        meta["headline"] = "%sの国への情報公開請求で、全部をそのまま見せたのは%.1f%%。%.1f%%は一部または全部が黒塗り・不開示でした%s。" % (
            fy(last), rate(tot["full"], tot["total"]) * 100, k * 100, ex)
        meta["headline_en"] = "Only %.1f%% of FOI decisions were full disclosure; %.1f%% were redacted or refused." % (rate(tot["full"], tot["total"]) * 100, k * 100)
    search = [{"n": r["agency"], "s": fy(last), "k": [["黒塗り率", "%.1f%%" % (r["kuro"] * 100)], ["不開示率", "%.1f%%" % (r["refuse"] * 100)]]} for r in out]
    oc.write(meta, R, search=search)


if __name__ == "__main__":
    oc.main(run)
