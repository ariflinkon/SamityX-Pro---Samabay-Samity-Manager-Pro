"""Samiti reference tests: Python mirrors of Loan_BuildSchedule (flat and declining,
whole-taka instalments, last instalment absorbs the rest) and YE_Allocate (s.34),
checked against hand calculations. The same expected numbers are asserted in
vba/modSamitiTests.bas inside Excel.  Run: python tests/test_reference.py
"""
import sys
from decimal import Decimal, ROUND_FLOOR


def cdec(x):
    return Decimal(format(x, ".15g")) if isinstance(x, float) else Decimal(x)


def rhu(x, digits=2):
    f = Decimal(10) ** digits
    v = cdec(x) * f
    v = (v + Decimal("0.5")).to_integral_value(ROUND_FLOOR) if v >= 0 else -((-v + Decimal("0.5")).to_integral_value(ROUND_FLOOR))
    return float(v / f)


def taka(x):
    return rhu(x, 0)


def schedule(p, rate, n, method, freq, basis="Annual"):
    ppy = {"Monthly": 12, "Weekly": 52, "Daily": 365}[freq]
    rows = []
    if method == "Declining":
        i = rate / 100.0 / ppy
        emi = taka(p / n) if i == 0 else taka(p * i / (1 - (1 + i) ** (-n)))
        bal = p
        for k in range(1, n + 1):
            intr = taka(bal * i)
            pr = emi - intr if k < n else bal
            pr = min(max(pr, 0), bal)
            rows.append((pr, intr))
            bal = rhu(bal - pr, 2)
    else:
        if basis == "Term":                                      # v1.8.0: flat rate for the whole loan
            sc_total = taka(p * rate / 100.0)
        else:
            sc_total = taka(p * rate / 100.0 * (n * 12.0 / ppy) / 12.0)
        inst = taka((p + sc_total) / n)
        sc_part = taka(sc_total / n)
        pr_part = inst - sc_part
        sp = ss = 0
        for k in range(1, n + 1):
            if k < n:
                rows.append((pr_part, sc_part)); sp += pr_part; ss += sc_part
            else:
                rows.append((rhu(p - sp, 2), rhu(sc_total - ss, 2)))
    return rows


def allocate(net, prior, rates):
    r = {"Reserve": 0, "BadLoan": 0, "CDF": 0, "Other": 0, "LossOffset": 0, "Dividend": 0}
    if net <= 0:
        return r
    r["Reserve"] = rhu(net * rates["RESERVE"] / 100)
    r["BadLoan"] = rhu(net * rates["BADLOAN"] / 100)
    r["CDF"] = rhu(net * rates["CDF"] / 100)
    r["Other"] = rhu(net * rates["OTHER"] / 100)
    rem = rhu(net - r["Reserve"] - r["BadLoan"] - r["CDF"] - r["Other"])
    if prior > 0 and rem > 0:
        r["LossOffset"] = min(rhu(rem * 0.5), prior)
        rem = rhu(rem - r["LossOffset"])
    r["Dividend"] = rem
    return r


def allocate_payment(amount, rows, ratio=False, with_savings=True, current=0):
    """Mirror of Loan_PlanPayment (no penalty): rows = [(sc_left, pr_left, sav_left, due)], instalments
    oldest first; savings only for due instalments and the current one. Returns per-row (sc, pr, sav)."""
    rem = rhu(amount)
    out = []
    for i, (rs, rp, rv, due) in enumerate(rows):
        if rem <= 0:
            out.append((0, 0, 0)); continue
        rv = rv if (with_savings and (due or i == current)) else 0
        tot = rhu(rs + rp + rv)
        if ratio and rem < tot:
            sc = rhu(rem * rs / tot); sv = rhu(rem * rv / tot); pr = rhu(rem - sc - sv)
            if pr > rp:
                sv = rhu(sv + pr - rp); pr = rp
            rem = 0
        else:
            sc = min(rs, rem); rem = rhu(rem - sc)
            pr = min(rp, rem); rem = rhu(rem - pr)
            sv = min(rv, rem); rem = rhu(rem - sv)
        out.append((sc, pr, sv))
    return out


def age_bucket(days, l1=30, l2=90, l3=180):
    if days <= 0:
        return 0
    return 1 if days <= l1 else 2 if days <= l2 else 3 if days <= l3 else 4


CASES = []


def check(name, got, want):
    CASES.append((name, got == want, got, want))



# v1.10.0 FDR: mirrors Fdr_CycleMonths / Fdr_CycleCount / Fdr_CycleLen / Fdr_CycleEnd /
# Fdr_CycleProfit / Fdr_TermProfit and the posting loop of Fdr_AccrueOne (no cycle twice).
def fdr_cycle_months(mode, tenure):
    cm = {"Monthly": 1, "Quarterly": 3}.get(mode, tenure)
    return max(0, min(cm, tenure))


def fdr_cycle_count(tenure, cm):
    return 0 if tenure <= 0 or cm <= 0 else -(-tenure // cm)


def fdr_cycle_len(k, cm, tenure):
    return max(0, min(cm, tenure - (k - 1) * cm))


def add_months(d, m):
    import calendar, datetime
    y, mo = divmod(d.month - 1 + m, 12)
    y += d.year
    mo += 1
    return datetime.date(y, mo, min(d.day, calendar.monthrange(y, mo)[1]))


def fdr_cycle_end(open_d, k, cm, tenure):
    return add_months(open_d, min(k * cm, tenure))


def fdr_cycle_profit(p, rate, months):
    return 0 if p <= 0 or rate <= 0 or months <= 0 else taka(p * rate / 1200.0 * months)


def fdr_term_profit(p, rate, tenure, mode):
    cm = fdr_cycle_months(mode, tenure)
    return sum(fdr_cycle_profit(p, rate, fdr_cycle_len(k, cm, tenure)) for k in range(1, fdr_cycle_count(tenure, cm) + 1))


def fdr_accrue(p, rate, tenure, mode, open_d, as_of, posted):
    """Cycles credited by one run; posted = set of cycle numbers already credited (updated)."""
    cm = fdr_cycle_months(mode, tenure)
    out = []
    for k in range(1, fdr_cycle_count(tenure, cm) + 1):
        if fdr_cycle_end(open_d, k, cm, tenure) > as_of:
            break
        if k not in posted:
            amt = fdr_cycle_profit(p, rate, fdr_cycle_len(k, cm, tenure))
            if amt > 0:
                posted.add(k)
                out.append((k, amt))
    return out

def main():
    # Flat: 12,000 at 12% for 12 months -> SC 1,440, instalment 1,120 (1,000 + 120)
    s = schedule(12000, 12, 12, "Flat", "Monthly")
    check("flat sc total", sum(r[1] for r in s), 1440)
    check("flat inst 1", s[0], (1000, 120))
    check("flat principal total", sum(r[0] for r in s), 12000)
    # Flat with rounding: 10,000 at 11% for 7 months -> SC = 10000*0.11*7/12 = 641.67 -> 642
    s = schedule(10000, 11, 7, "Flat", "Monthly")
    check("flat2 sc total", sum(r[1] for r in s), 642)
    # instalment = round(10,642 / 7 = 1,520.29) = 1,520 -> SC round(642/7) = 92, principal 1,428
    check("flat2 inst 1", s[0], (1428, 92))
    check("flat2 last absorbs", s[-1], (1432, 90))           # 10,000 - 6x1,428 ; 642 - 6x92
    # Weekly flat: 46,000 at 12% for 46 weeks -> months = 46*12/52 = 10.615 -> SC = 4,883.08 -> 4,883
    s = schedule(46000, 12, 46, "Flat", "Weekly")
    check("weekly sc total", sum(r[1] for r in s), 4883)
    check("weekly principal total", sum(r[0] for r in s), 46000)
    # Declining: 10,000 at 12% monthly for 12 -> EMI 888.49 -> 888; first interest 100, first principal 788
    s = schedule(10000, 12, 12, "Declining", "Monthly")
    check("declining inst 1", s[0], (788, 100))
    check("declining principal total", round(sum(r[0] for r in s), 2), 10000)
    check("declining last clears", s[-1][0] > 0, True)
    # v1.8.0 acceptance test 3: 10,000 at 10% flat for the whole term, 10 instalments -> 1,100
    s = schedule(10000, 10, 10, "Flat", "Monthly", "Term")
    check("term flat inst 1", s[0], (1000, 100))
    check("term flat sc total", sum(r[1] for r in s), 1000)
    check("term flat weekly same", schedule(10000, 10, 10, "Flat", "Weekly", "Term")[0], (1000, 100))
    check("annual basis unchanged", schedule(10000, 12, 12, "Flat", "Monthly")[0], (833, 100))
    # test 4: 1,150 = 100 interest + 1,000 principal + 50 savings
    rows = [(100, 1000, 50, False)] + [(100, 1000, 50, False)] * 9
    check("1150 interest-first", allocate_payment(1150, rows)[0], (100, 1000, 50))
    check("1100 savings last", allocate_payment(1100, rows)[0], (100, 1000, 0))
    check("575 ratio", allocate_payment(575, rows, ratio=True)[0], (50, 500, 25))
    check("575 interest-first", allocate_payment(575, rows)[0], (100, 475, 0))
    check("advance: no savings for later instalments", allocate_payment(2300, rows)[1], (100, 1000, 0))
    check("inactive member: no savings", allocate_payment(1150, rows, with_savings=False)[0], (100, 1000, 0))
    later = [(0, 0, 50, True), (100, 1000, 50, True)] + [(100, 1000, 50, False)] * 8
    check("savings of a paid instalment collected once due", allocate_payment(1200, later, current=1)[:2], [(0, 0, 50), (100, 1000, 50)])
    check("ageing buckets 30/90/180", [age_bucket(d) for d in (0, 15, 45, 120, 200)], [0, 1, 2, 3, 4])
    # s.34 allocation
    rates = {"RESERVE": 15, "BADLOAN": 10, "CDF": 3, "OTHER": 0}
    a = allocate(100000, 0, rates)
    check("s34 reserve", a["Reserve"], 15000)
    check("s34 badloan", a["BadLoan"], 10000)
    check("s34 cdf", a["CDF"], 3000)
    check("s34 dividend", a["Dividend"], 72000)
    a = allocate(100000, 20000, rates)
    check("s34 loss offset", a["LossOffset"], 20000)
    check("s34 dividend after loss", a["Dividend"], 52000)
    a = allocate(100000, 50000, rates)
    check("s34 half remainder cap", a["LossOffset"], 36000)
    check("s34 loss no profit", allocate(-500, 0, rates)["Dividend"], 0)
    # v1.10.0 FDR life cycle
    import datetime
    check("fdr monthly 1,00,000 at 12%", fdr_cycle_profit(100000, 12, fdr_cycle_len(1, fdr_cycle_months("Monthly", 12), 12)), 1000)
    check("fdr quarterly", fdr_cycle_profit(100000, 12, fdr_cycle_len(1, fdr_cycle_months("Quarterly", 12), 12)), 3000)
    check("fdr at maturity 1 year", fdr_cycle_profit(100000, 12, fdr_cycle_len(1, fdr_cycle_months("Maturity", 12), 12)), 12000)
    check("fdr term monthly", fdr_term_profit(100000, 12, 12, "Monthly"), 12000)
    check("fdr term quarterly", fdr_term_profit(100000, 12, 12, "Quarterly"), 12000)
    check("fdr 7 months quarterly cycles", fdr_cycle_count(7, 3), 3)
    check("fdr 7 months quarterly last cycle", fdr_cycle_len(3, 3, 7), 1)
    check("fdr 7 months quarterly term", fdr_term_profit(100000, 12, 7, "Quarterly"), 7000)
    check("fdr 10 years monthly cycles", fdr_cycle_count(120, 1), 120)
    check("fdr cycle end 31 Jan + 1", fdr_cycle_end(datetime.date(2026, 1, 31), 1, 1, 12), datetime.date(2026, 2, 28))
    check("fdr cycle end 31 Jan + 2", fdr_cycle_end(datetime.date(2026, 1, 31), 2, 1, 12), datetime.date(2026, 3, 31))
    check("fdr last cycle ends on maturity", fdr_cycle_end(datetime.date(2026, 1, 15), 3, 3, 7), datetime.date(2026, 8, 15))
    posted = set()
    od = datetime.date(2026, 1, 10)
    check("fdr run 1: 3 cycles", fdr_accrue(100000, 12, 12, "Monthly", od, datetime.date(2026, 4, 10), posted), [(1, 1000), (2, 1000), (3, 1000)])
    check("fdr run 2 same day: nothing twice", fdr_accrue(100000, 12, 12, "Monthly", od, datetime.date(2026, 4, 10), posted), [])
    check("fdr run 3 next day: nothing", fdr_accrue(100000, 12, 12, "Monthly", od, datetime.date(2026, 4, 11), posted), [])
    check("fdr run at maturity: 9 more", len(fdr_accrue(100000, 12, 12, "Monthly", od, datetime.date(2027, 1, 10), posted)), 9)
    check("fdr whole term once", sorted(posted), list(range(1, 13)))
    check("fdr 10-year quarterly term at 10%", fdr_term_profit(500000, 10, 120, "Quarterly"), 500000)
    fails = [c for c in CASES if not c[1]]
    for name, ok, got, want in fails:
        print(f"FAIL {name}: got {got!r} want {want!r}")
    print(f"samiti tests: {len(CASES) - len(fails)}/{len(CASES)} passed")
    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(main())
