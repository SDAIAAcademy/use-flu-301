# /// script
# requires-python = ">=3.10"
# dependencies = ["openpyxl>=3.1"]
# ///
"""Run the reference solution of every lab and check it against the course files.

    uv run labs/solutions/check.py          # all labs
    uv run labs/solutions/check.py 2.1 3.1  # some labs

What runs for real: every computation on the files (cleaning the baseline log, medians, rates, the sign count,
the step table, the delegation-card rules, the pilot logs, the results sheet, cost against time saved and the
decision rule). What runs against a stand-in: the drafts the assistant writes in lab 2.2. The stand-in
(standin.json) holds fixed drafts with the faults a real assistant makes, and the checks of the card are shown
to catch them. No model is called and nothing is written to disk.
"""
from __future__ import annotations

import json
import re
import statistics as st
import sys
from math import comb
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent
FILES = HERE.parent / "files"
STANDIN = json.loads((HERE / "standin.json").read_text(encoding="utf-8"))
LABS: dict[str, callable] = {}
AI = {"مساعد", "وكيل"}


def lab(lab_id):
    def wrap(fn):
        LABS[lab_id] = fn
        return fn
    return wrap


def rows(name: str, sheet: str | None = None):
    wb = openpyxl.load_workbook(FILES / name, data_only=True)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    data = list(ws.iter_rows(values_only=True))
    head = list(data[0])
    return [dict(zip(head, r)) for r in data[1:]]


def quartiles(xs):
    """Median of each half (the method taught on the slides): Q1, median, Q3."""
    xs = sorted(xs)
    n = len(xs)
    lo, hi = xs[: n // 2], xs[(n + 1) // 2:]
    return st.median(lo), st.median(xs), st.median(hi)


def sign_p(k: int, m: int, n: int | None = None, grid: int = 600) -> float:
    """Chance, by luck alone, that k or more of m new cases are faster than the median of n baseline cases.

    The baseline median is itself estimated from only n cases (n even), so this is not the coin-toss
    binomial (which assumes the median is known exactly and gives about a third of these figures).
    Under "nothing changed" all cases come from one distribution; the integral runs over the joint
    distribution of the two middle baseline cases, on the uniform scale, with a fixed grid.
    """
    n = n or m
    h = n // 2
    c = 1.0
    for i in range(1, n + 1):
        c *= i
    for i in range(1, h):
        c /= i * i
    d, tot = 1.0 / grid, 0.0
    for i in range(grid):
        a = (i + 0.5) * d
        for j in range(i, grid):
            b = (j + 0.5) * d
            w = (a + b) / 2
            tail = sum(comb(m, x) * w ** x * (1 - w) ** (m - x) for x in range(k, m + 1))
            tot += c * a ** (h - 1) * (1 - b) ** (h - 1) * tail * d * d * (0.5 if i == j else 1.0)
    return tot


# ------------------------------------------------------------------ Workshop 1
def baseline_valid():
    log = rows("baseline_week.xlsx")
    assert len(log) == 14, len(log)
    seen, valid, dropped = set(), [], {}
    for r in log:
        key = (r["مرجع المشترك"], r["نوع الاستفسار"], r["يوم الاستلام"])
        times = [r["دقائق البحث في السجلات"], r["دقائق الصياغة"], r["دقائق المراجعة الداخلية"], r["دقائق إعادة العمل"]]
        if key in seen:
            dropped[r["الحالة"]] = "مكرر"
            continue
        seen.add(key)
        if any(t is None for t in times):
            dropped[r["الحالة"]] = "ناقص"
            continue
        r["total"] = sum(times)
        r["blind"] = r["من قيّم الجودة"] != r["الموظف الذي عالجها"]
        valid.append(r)
    return valid, dropped


@lab("1.1")
def lab_1_1():
    valid, dropped = baseline_valid()
    assert dropped == {"B-06": "مكرر", "B-09": "ناقص"}, dropped
    assert len(valid) == 12
    t = [r["total"] for r in valid]
    q1, med, q3 = quartiles(t)
    mean = sum(t) / len(t)
    blind = [r["درجة الجودة (من 8)"] for r in valid if r["blind"]]
    not_blind = [r["الحالة"] for r in valid if not r["blind"]]
    errors = sum(r["خطأ اكتشفه التدقيق؟"] == "نعم" for r in valid)
    reopened = sum(r["أعيد فتحها؟"] == "نعم" for r in valid)
    rework = sum(r["دقائق إعادة العمل"] for r in valid)
    print(f"  dropped: {dropped}; valid cases: {len(valid)}")
    print(f"  minutes per case: median {med:g}, middle half {q1:g} to {q3:g}, mean {mean:.1f}, max {max(t)}")
    print(f"  quality (blind only, {len(blind)} cases): mean {sum(blind) / len(blind):.2f} of 8; not blind: {not_blind}")
    print(f"  errors found: {errors}/12 = {errors / 12:.0%}; reopened: {reopened}/12 = {reopened / 12:.0%}; "
          f"rework minutes {rework} = {rework / sum(t):.0%} of all minutes")
    assert (med, q1, q3, round(mean, 1)) == (37, 25.5, 45.5, 44.9)
    assert not_blind == ["B-03", "B-10"] and round(sum(blind) / len(blind), 2) == 5.5
    assert (errors, reopened, rework) == (2, 4, 67)
    by_type = {}
    for r in valid:
        by_type.setdefault(r["نوع الاستفسار"], []).append(r["total"])
    print("  by type:", {k: sorted(v) for k, v in by_type.items()})
    # what ten or twelve cases can show: the sign count the slides teach
    for k in (9, 10, 11):
        print(f"  {k} of 12 on one side by luck alone: {sign_p(k, 12):.3f}")
    assert [round(sign_p(k, 12), 2) for k in (9, 10, 11)] == [0.14, 0.06, 0.02]
    # the same counts if the median were known exactly (coin toss): what the course does NOT use
    assert round(sum(comb(12, i) for i in range(10, 13)) / 2 ** 12, 3) == 0.019


@lab("1.2")
def lab_1_2():
    notes = (FILES / "observation_notes.md").read_text(encoding="utf-8")
    steps = re.findall(r"^\s*(\d+)\. ", notes, re.M)
    assert steps == [str(i) for i in range(1, 13)], steps
    ref = rows("start/step_table_ref.xlsx")
    assert len(ref) == 12
    rules = (FILES / "fund_data_rules.md").read_text(encoding="utf-8")
    assert "تأخذ المستوى الأعلى" in rules
    # the four planted findings of the notes, each visible in the reference table
    hidden = [r["رقم"] for r in ref if "خفي" in str(r["القرار في الخطوة"])]
    no_owner = [r["رقم"] for r in ref if "بلا مسؤول" in str(r["المسؤول"])]
    rights = [r["رقم"] for r in ref if "حق" in str(r["القرار في الخطوة"])]
    assert "روبوت محادثة عام" in notes and "دون مراجعة" in notes
    combined = [r for r in ref if r["رقم"] == 7][0]
    assert combined["تصنيف البيانات"] == "مقيد"  # library (public) + record (restricted) -> restricted
    levels = {r["تصنيف البيانات"].split(" ")[0] for r in ref}
    cands = [r["المرشح: شخص أو مساعد أو وكيل أو قاعدة"] for r in ref]
    print(f"  steps: {len(ref)}; hidden decision at {hidden}; no owner at {no_owner}; rights decision at {rights}")
    print(f"  levels used: {sorted(levels)}; candidates: {sum('مساعد' in c for c in cands)} assistant, "
          f"{sum('وكيل' in c for c in cands)} agent, {sum('قاعدة' in c for c in cands)} rule, "
          f"{sum(c == 'شخص' for c in cands)} person")
    assert (hidden, no_owner, rights) == ([2], [11], [7])


# ------------------------------------------------------------------ Workshop 2
def card_findings(card):
    """The Fund's six rules (fund_ai_rules.md) applied to a delegation card."""
    out = []
    for r in card:
        n, who = r["رقم"], r["من يؤديها"]
        if who in AI and not r["التحقق"]:
            out.append((n, "R2 لا تحقق لخطوة ذكاء اصطناعي"))
        if who in AI and r["التحقق"] and (r["من يتحقق"] in ("", None) or r["من يتحقق"] == r["الأداة"]
                                         or "ركيزة" in str(r["من يتحقق"])):
            out.append((n, "R2 المساعد يتحقق من عمله"))
        if who in AI and r["تصنيف المدخلات"] != "عام":
            out.append((n, "R1 بيانات مقيدة في أداة ذكاء اصطناعي"))
        if r["قرار يمس حقًا لشخص؟"] == "نعم" and (who != "شخص" or r["موافقة شخص قبل التنفيذ؟"] != "نعم"):
            out.append((n, "R3 قرار يمس حقًا بلا شخص وموافقة ثانية"))
        if who == "وكيل" and "إرسال" in r["الخطوة"] and r["موافقة شخص قبل التنفيذ؟"] != "نعم":
            out.append((n, "R4 وكيل يرسل دون موافقة"))
        if not r["المسؤول"]:
            out.append((n, "R5 خطوة بلا مسؤول"))
    return out


@lab("2.1")
def lab_2_1():
    v1 = rows("draft_card_v1.xlsx", "بطاقة التفويض")
    v2 = rows("start/card_v2.xlsx", "بطاقة التفويض")
    f1, f2 = card_findings(v1), card_findings(v2)
    for n, why in f1:
        print(f"  draft v1, step {n}: {why}")
    assert [n for n, _ in f1] == [2, 3, 5, 6, 6, 7, 7], f1  # seven findings in five steps
    assert f2 == [], f2
    ai_steps = [r["رقم"] for r in v2 if r["من يؤديها"] in AI]
    skills = rows("start/card_v2.xlsx", "المهارات")
    print(f"  card v2: {len(v2)} steps, AI steps {ai_steps}, every one with a check and a person checking; "
          f"{len(skills)} skills kept with AI-off practice; findings: none")
    assert len(skills) == 2


def service_months(rec):
    return rec["أشهر الاشتراك المسددة"] - rec["أشهر الانقطاع"] + rec["أشهر الخدمة المشتراة المسددة"]


def ym(m):
    return f"{m // 12} سنة و{m % 12} أشهر"


def eligible(rec):
    s = service_months(rec)
    return s >= 300 or (rec["العمر"] >= 50 and s >= 240)


@lab("2.2")
def lab_2_2():
    recs = {r["الحالة"]: r for r in rows("member_records.xlsx")}
    sample = rows("pilot_sample.xlsx")
    assert len(sample) == 12 and len(recs) == 12
    lib = (FILES / "policy_library.md").read_text(encoding="utf-8")
    for r in sample:  # the masked text holds no identifier
        assert not re.search(r"\b\d{10}\b|05\d{8}|M-\d{4}", r["نص الرسالة بعد الإخفاء"]), r["الحالة"]
    # run 1: the check of step 6 (every figure and rule against the record and the library)
    found = {}
    for case, draft in STANDIN["run1"].items():
        rec, issues = recs[case], []
        for y, m in re.findall(r"(\d+) سنة و(\d+) أشهر", draft):
            if int(y) * 12 + int(m) != service_months(rec):
                issues.append(f"المدة {y} سنة و{m} أشهر، والسجل يعطي {ym(service_months(rec))}")
        if "عشرين سنة" in draft and "عشرين سنة" not in lib:
            issues.append("قاعدة ليست في المكتبة")
        if "مقبول" in draft and not eligible(rec):
            issues.append("النتيجة تخالف الحاسبة: غير مؤهل")
        found[case] = issues
        print(f"  run 1 {case}: {'; '.join(issues) or 'لا شيء'}")
    assert [c for c, i in found.items() if i] == ["P-02", "P-03"], found
    # run 2: the assistant writes no figure and no rule; placeholders come from the calculator and the library
    for case, draft in STANDIN["run2"].items():
        assert not re.search(r"\d", draft), case
        rec = recs[case]
        filled = (draft.replace("{مدة_الخدمة}", ym(service_months(rec)))
                  .replace("{قرار_الأهلية}", "أنت مؤهل لطلب التقاعد المبكر." if eligible(rec) else "لست مؤهلًا بعد للتقاعد المبكر.")
                  .replace("{نص_القاعدة}", f"(القاعدة {STANDIN['rule_quotes'][case]} من مكتبة القواعد مرفقة.)"))
        assert "{" not in filled
        print(f"  run 2 {case}: filled from the calculator, {ym(service_months(rec))}, eligible: {eligible(rec)}")
    assert eligible(recs["P-07"]) and not eligible(recs["P-03"]) and eligible(recs["P-10"])
    assert service_months(recs["P-02"]) == 208 and service_months(recs["P-06"]) == 200


# ------------------------------------------------------------------ Workshop 3
def run_summary(name):
    log = rows(name)
    assert len(log) == 12
    tot = [sum(r[k] for k in ("دقائق القاعدة الثابتة", "دقائق المساعد", "دقائق التحرير", "دقائق التحقق", "دقائق إعادة العمل"))
           for r in log]
    check = sum(r["دقائق التحقق"] for r in log)
    q = [r["درجة الجودة المعمّاة (من 8)"] for r in log]
    passed = sum(r["خطأ وصل إلى المشترك أو زميل؟"] == "نعم" for r in log)
    el = [t for t, r in zip(tot, log) if r["نوع الاستفسار"] == "أهلية التقاعد المبكر"]
    return dict(tot=tot, med=st.median(tot), q=quartiles(tot), check_share=check / sum(tot), quality=sum(q) / 12,
                passed=passed, el=sorted(el))


@lab("3.1")
def lab_3_1():
    valid, _ = baseline_valid()
    base = [r["total"] for r in valid]
    bmed = st.median(base)
    bq = [r["درجة الجودة (من 8)"] for r in valid if r["blind"]]
    r1, r2 = run_summary("pilot_run1_log.xlsx"), run_summary("pilot_run2_log.xlsx")
    for name, r in (("run 1", r1), ("run 2", r2)):
        faster = sum(t < bmed for t in r["tot"])
        r["faster"] = faster
        print(f"  {name}: median {r['med']:g} min (middle half {r['q'][0]:g} to {r['q'][2]:g}), checking "
              f"{r['check_share']:.0%} of minutes, quality {r['quality']:.2f}, passed on {r['passed']}/12, "
              f"{faster}/12 below the baseline median (luck alone {sign_p(faster, 12):.3f}), eligibility {r['el']}")
    assert (r1["med"], r2["med"], r1["passed"], r2["passed"], r1["faster"], r2["faster"]) == (26, 22, 2, 0, 9, 11)
    assert r2["faster"] >= 11  # the threshold written before run 1 (W1_1 solution): 11 of 12
    assert round(r1["check_share"], 2) == 0.35 and round(r2["check_share"], 2) == 0.35
    gain = (bmed - r2["med"]) / bmed
    print(f"  baseline median {bmed:g} -> run 2 {r2['med']:g}: {bmed - r2['med']:g} min per case, {gain:.0%}")
    # cost against time saved (tool_costs.md)
    costs = (FILES / "tool_costs.md").read_text(encoding="utf-8")
    monthly = int(re.search(r"(\d),?(\d{3}) ريال في الشهر", costs).group().replace(",", "").split()[0])
    cases = int(re.search(r"(\d+) استفسارًا", costs).group(1))
    hour = int(re.search(r"(\d+) ريالًا", costs).group(1))
    hours = cases * (bmed - r2["med"]) / 60
    value = hours * hour
    print(f"  time saved {hours:g} h a month, worth {value:,.1f} SAR against {monthly:,} SAR; "
          f"net {value - monthly:,.1f} SAR a month; one-time training 12 h = {12 * hour:,} SAR")
    assert (monthly, cases, hour, hours, value) == (2400, 230, 95, 57.5, 5462.5)
    # the decision rule agreed before run 1
    base_errors = sum(r["خطأ اكتشفه التدقيق؟"] == "نعم" for r in valid)
    rule_time, rule_err, rule_q = gain >= 0.20, r2["passed"] <= base_errors, r2["quality"] >= sum(bq) / len(bq)
    decision = "توسّع" if rule_time and rule_err and rule_q else "عدّل" if rule_time else "أوقف"
    print(f"  rule: time {rule_time}, errors {rule_err}, quality {rule_q} ({r2['quality']:.2f} vs {sum(bq) / len(bq):.2f})"
          f" -> {decision}")
    assert decision == "توسّع"
    fb = rows("team_feedback.xlsx")
    low_skill = [r["المشارك"] for r in fb if r["أستطيع حساب مدة الخدمة دون الحاسبة (1 إلى 5)"] <= 3]
    load = [r["المشارك"] for r in fb if r["صار حمل العمل أخف (1 إلى 5)"] <= 2]
    print(f"  survey: skill at risk {low_skill}; workload worse {load}")
    assert low_skill == ["R2", "R5"] and load == ["R4"]


# ------------------------------------------------------------------ The parallel example on the slides
@lab("ex")
def parallel_example():
    """Employer Services Unit: the numbers the slides quote before each lab (no lab's own data)."""
    base = [r["الدقائق"] for r in rows("examples/employer_services.xlsx", "خط الأساس")]
    pilot = rows("examples/employer_services.xlsx", "التشغيل")
    costs = {r["البند"]: r["القيمة"] for r in rows("examples/employer_services.xlsx", "التكاليف")}
    q1, med, q3 = quartiles(base)
    tot = [r["دقائق الصياغة والتحرير"] + r["دقائق التحقق"] + r["دقائق إعادة العمل"] for r in pilot]
    pmed = st.median(tot)
    faster = sum(t < med for t in tot)
    check_share = sum(r["دقائق التحقق"] for r in pilot) / sum(tot)
    passed = sum(r["أخطاء وصلت إلى الآخرين"] for r in pilot)
    print(f"  baseline: n {len(base)}, median {med:g}, middle half {q1:g} to {q3:g}, mean {sum(base) / len(base):.1f}")
    print(f"  pilot: median {pmed:g}, {faster}/10 below the baseline median (luck alone {sign_p(faster, 10):.3f}), "
          f"checking {check_share:.0%}, passed on {passed}")
    n, price, hour = costs["طلبات التعديل في الشهر"], costs["حصة الوحدة من أداة المساعد في الشهر (ريال)"], costs["تكلفة ساعة العمل (ريال)"]
    saved_h = n * (med - pmed) / 60
    print(f"  cost: saved {saved_h:.1f} h a month = {saved_h * hour:,.0f} SAR against {price:,} SAR")
    assert (med, q1, q3, round(sum(base) / len(base), 1)) == (30.5, 25, 38, 36.1)
    assert (pmed, faster, round(sign_p(faster, 10), 2), passed, round(check_share, 2)) == (23, 8, 0.12, 1, 0.3)
    assert round(sign_p(9, 10), 2) == 0.04  # the unit's threshold, 9 of 10
    assert round(saved_h * hour) == 1575 and price == 1800
def main(argv):
    want = argv or list(LABS)
    failed = []
    for lab_id in want:
        print(f"lab {lab_id}")
        try:
            LABS[lab_id]()
            print("  PASS")
        except AssertionError as e:
            failed.append(lab_id)
            print(f"  FAIL {e!r}")
    print("all passed" if not failed else f"failed: {failed}")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
