// FnF calculation logic — implements PRD §8 Business Rules & Calculation Formulas.
// Open Items (PRD §10): TDS methodology and Incentive/PLI treatment are not finalized.
// Both are carried as manual input fields until stakeholder sign-off defines the formula.

// New PF rule: from October 2026 the monthly PF is ₹3,000. PMS still reports the old
// capped figure (₹1,800) for employees at the ceiling, so any PF at or above the old
// cap is raised to ₹3,000 from that month on; smaller PF amounts (partial or no PF)
// are left as they are, and earlier months keep the old amount.
const PF_OLD_CAP = 1800;
const PF_NEW_MONTHLY = 3000;
const PF_NEW_FROM = '2026-10'; // first month at the new amount (YYYY-MM)

function pfForMonth(basePf, ym) {
  const pf = Number(basePf) || 0;
  return ym >= PF_NEW_FROM && pf >= PF_OLD_CAP ? Math.max(pf, PF_NEW_MONTHLY) : pf;
}

// The month an LWD falls in, and the one before it — the two months a settlement's PF covers.
function pfMonthsForLwd(lwd) {
  const current = lwd ? lwd.slice(0, 7) : new Date().toISOString().slice(0, 7);
  const [y, m] = current.split('-').map(Number);
  const prev = m === 1 ? `${y - 1}-12` : `${y}-${String(m - 1).padStart(2, '0')}`;
  return { current, previous: prev };
}

// New gratuity rule: gratuity is payable once the employee has completed MORE than 4 years 6 months (4.5 in decimal years)
// (previously more than 5). Amount = 50% of Gross Salary ÷ 26 × 15 × Tenure.
const GRATUITY_MIN_YEARS = 4.5; // 4 years 6 months

function computeGratuity(grossSalary, tenureYears) {
  const gross = Number(grossSalary || 0);
  const years = Number(tenureYears || 0);
  // The tiny 1e-9 keeps an exact half (e.g. 15,187.50) rounding up instead of down on floating-point error.
  return years > GRATUITY_MIN_YEARS ? Math.round(((0.5 * gross) / 26) * 15 * years + 1e-9) : 0;
}

// Years of service from date of joining up to `asOf` (the last working day), to two decimals so
// the 4.6-year limit is judged on real service rather than a value rounded to one decimal.
function tenureYearsBetween(doj, asOf) {
  if (!doj) return 0;
  const end = asOf ? new Date(asOf) : new Date();
  const years = (end.getTime() - new Date(doj).getTime()) / (365.25 * 24 * 3600 * 1000);
  return Math.max(0, Math.round(years * 100) / 100);
}

function calc(rec) {
  const c = rec.comp || {};
  const d = rec.dues || {};

  const grossSalary = Number(c.grossSalary || 0);
  const epf = pfForMonth(c.epf, pfMonthsForLwd(rec.lwd).current); // PF for the LWD month
  const workingDays = Number(c.workingDays || 0);
  const presentDays = Number(c.presentDays || 0);
  const tenureYears = Number(c.tenureYears || 0);

  // FR-3.2: Salary = Gross Salary ÷ Working Days × Present Days
  const salary = workingDays > 0 ? (grossSalary / workingDays) * presentDays : 0;

  // FR-3.3: PF = EPF# ÷ Working Days × Present Days
  const pf = workingDays > 0 ? (epf / workingDays) * presentDays : 0;

  const gratuity = computeGratuity(grossSalary, tenureYears);

  // FR-3.5: Notice Pay as recorded in No Dues Panel (HR → Notice Pay sub-department); PF excluded
  const noticePay = d.noticePay && d.noticePay.applicable ? Number(d.noticePay.amount || 0) : 0;

  // FR-2.2: Exam Dues — deduct only if "Yes Required"
  const examDeduct = d.exam && d.exam.required === 'yes_required' ? Number(d.exam.amount || 0) : 0;

  // FR-2.3: WFH Dues — deduct only if balance is negative
  const wfhBalance = Number((d.wfh && d.wfh.balance) || 0);
  const wfhDeduct = wfhBalance < 0 ? Math.abs(wfhBalance) : 0;

  // FR-3.9: Loan & Advance — outstanding recovery
  const loanAdv = Number((d.loanAdvance && d.loanAdvance.amount) || 0);

  // FR-3.10: TA Bill reconciliation — positive = owed to employee, negative = recoverable
  const taBill = Number(c.taBill || 0);

  // FR-3.11: NPS / VPF entries in Net Payable Panel
  const nps = Number(c.nps || 0);
  const vpf = Number(c.vpf || 0);

  // FR-3.6 / FR-3.7: TDS and Incentive/PLI — Open Items §10, manual input until finalized
  const tds = Number(c.tds || 0);
  const pli = Number(c.pli || 0);

  const earnings = salary + pf + gratuity + noticePay + pli + (taBill > 0 ? taBill : 0);
  const deductions = examDeduct + wfhDeduct + loanAdv + tds + nps + vpf + (taBill < 0 ? Math.abs(taBill) : 0);
  const net = earnings - deductions;

  return { salary, pf, gratuity, noticePay, examDeduct, wfhDeduct, loanAdv, taBill, nps, vpf, tds, pli, earnings, deductions, net };
}

function recStatus(rec) {
  if (rec.closure && rec.closure.expLetter && rec.closure.slips) return 'closed';
  if (rec.started) return 'active';
  return 'pending';
}

function daysBetween(a, b) {
  return Math.round((new Date(b) - new Date(a)) / 86400000);
}

// Working days after `a` up to and including `b` — Saturdays, Sundays and the mandatory holidays do not
// count, so an LWD on a Friday and an email on Monday is 1 day. A date on or before `a` gives the plain difference.
function workingGapDays(a, b) {
  if (!a || !b) return 0;
  if (b <= a) return daysBetween(a, b);
  const [ay, am, ad] = a.split('-').map(Number), [by, bm, bd] = b.split('-').map(Number);
  const cur = new Date(Date.UTC(ay, am - 1, ad + 1)), stop = Date.UTC(by, bm - 1, bd);
  let n = 0;
  for (; cur.getTime() <= stop; cur.setUTCDate(cur.getUTCDate() + 1)) {
    const y = cur.getUTCFullYear(), m = cur.getUTCMonth(), d = cur.getUTCDate();
    if (isWeekendUTC(y, m, d) || isMandatoryHoliday(m, d)) continue;
    n++;
  }
  return n;
}

// Success Criterion §12 / process note: FnF sheet should reach the employee within 2 days of LWD.
function recSla(rec, asOfDate) {
  if (!rec.lwd) return { state: 'na', label: '—' };
  if (rec.emailSentDate) {
    const gap = workingGapDays(rec.lwd, rec.emailSentDate);
    return gap <= 2 ? { state: 'within', label: `Sent day ${gap}` } : { state: 'breached', label: `Sent day ${gap} (late)` };
  }
  const elapsed = workingGapDays(rec.lwd, asOfDate);
  if (elapsed < 0) return { state: 'upcoming', label: `LWD in ${-elapsed}d` };
  if (elapsed > 2) return { state: 'breached', label: `${elapsed}d overdue — not sent` };
  return { state: 'waiting', label: `Day ${elapsed} of 2 — not sent yet` };
}

const MONTH_NAMES = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

// Labels the two months a settlement typically spans (LWD's month + the one before),
// matching how HR names the "Salary (August)" / "Salary (July)" style line items.
function settlementMonthLabels(lwd) {
  if (!lwd) return { current: 'Current Month', previous: 'Previous Month' };
  const d = new Date(lwd);
  const current = MONTH_NAMES[d.getMonth()];
  const previous = MONTH_NAMES[(d.getMonth() + 11) % 12];
  return { current, previous };
}

// 'YYYY-MM' -> month name, for the optional "earlier unpaid month" lines.
function monthNameOf(ym) {
  const m = Number(String(ym || '').slice(5, 7));
  return m >= 1 && m <= 12 ? MONTH_NAMES[m - 1] : '';
}

// Sums the detailed settlement breakdown (rec.settlement) — independent of calc()'s
// simplified comp/dues model. This mirrors the HR FnF sheet template line-for-line.
function settlementCalc(rec) {
  const e = (rec.settlement && rec.settlement.earnings) || {};
  const d = (rec.settlement && rec.settlement.deductions) || {};
  const num = (v) => Number(v || 0);

  const earningsTotal = num(e.salaryCurrentMonth) + num(e.salaryPreviousMonth) + num(e.salaryEarlierMonth) + num(e.incentives)
    + num(e.taBillPositive) + num(e.gratuity) + num(e.otherReimbursement) + num(e.noticePeriodPay);

  const deductionsTotal = num(d.pfCurrentMonth) + num(d.pfPreviousMonth) + num(d.pfEarlierMonth) + num(d.examDues) + num(d.wfhDues)
    + num(d.nps) + num(d.vpf) + num(d.taBillNegative) 
    + num(d.pluxeeMeal) + num(d.esi) + num(d.tds) + num(d.pt);

  return { earningsTotal, deductionsTotal, netPayable: earningsTotal - deductionsTotal };
}

// Mandatory company holidays — excluded from working/present days only when
// they land on a weekday (a holiday on a weekend is already excluded as a
// weekend, so it must not be double-deducted). [month(0-idx), day].
const MANDATORY_HOLIDAYS = [[0, 1], [0, 26], [7, 15], [9, 2]];

function parseYMD(s) {
  const [y, m, d] = s.split('-').map(Number);
  return { y, m: m - 1, d };
}
function isWeekendUTC(y, m, d) {
  const day = new Date(Date.UTC(y, m, d)).getUTCDay();
  return day === 0 || day === 6;
}
function isMandatoryHoliday(m, d) {
  return MANDATORY_HOLIDAYS.some(([hm, hd]) => hm === m && hd === d);
}
function daysInMonth(y, m) {
  return new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
}
function countEligibleDays(y, m, fromDay, toDay) {
  let count = 0;
  for (let d = fromDay; d <= toDay; d++) {
    if (isWeekendUTC(y, m, d)) continue;
    if (isMandatoryHoliday(m, d)) continue;
    count++;
  }
  return count;
}

// Working Days = every day in the LWD's month except Sat/Sun and the 4
// mandatory holidays (only when they fall on a weekday).
// Present Days = the same count but only through the LWD (inclusive) — days
// after LWD are never counted, even if they'd otherwise be eligible.
// With no LWD yet, falls back to `fallbackDate`'s month, full month for both.
function computeWorkingPresentDays(lwd, fallbackDate) {
  const p = lwd ? parseYMD(lwd) : parseYMD(fallbackDate || new Date().toISOString().slice(0, 10));
  const total = daysInMonth(p.y, p.m);
  const workingDays = countEligibleDays(p.y, p.m, 1, total);
  const presentDays = lwd ? countEligibleDays(p.y, p.m, 1, p.d) : workingDays;
  return { workingDays, presentDays };
}

// Salary Release Condition: salary for the month of resignation (DOR) is put on
// hold when LWD falls in a later calendar month; it is then released in full
// alongside the LWD month's salary, pro-rated up to LWD. Notice is 1 month, so
// "later month" is normally the next one (a 31 Jan resignation can reach 2 Mar).
// DOR and LWD in the same month hold nothing.
function monthIndex(ymd) {
  const [y, m] = ymd.split('-').map(Number);
  return y * 12 + (m - 1);
}
function computeSalarySplit(grossSalary, dor, lwd, workingDays, presentDays) {
  const gross = Number(grossSalary || 0);
  const salaryCurrentMonth = workingDays > 0 ? Math.round((gross / workingDays) * presentDays) : 0;
  const heldFromResignationMonth = dor && lwd && monthIndex(lwd) > monthIndex(dor);
  const salaryPreviousMonth = heldFromResignationMonth ? gross : 0;
  return { salaryCurrentMonth, salaryPreviousMonth };
}

// Notice Period Pay = for each month the notice days fall in: Gross ÷ that month's Working Days
// × the notice days in that month. A notice that runs from November into December is paid
// November's days at November's rate and December's days at December's rate.
function computeNoticePay(grossSalary, lwd, endDate) {
  const gross = Number(grossSalary || 0);
  if (!lwd || !endDate || endDate <= lwd) return 0;
  const start = parseYMD(lwd), end = parseYMD(endDate);
  const cur = new Date(Date.UTC(start.y, start.m, start.d + 1));
  const stop = Date.UTC(end.y, end.m, end.d);
  const perMonth = new Map(); // "y-m" -> notice days in that month
  for (; cur.getTime() <= stop; cur.setUTCDate(cur.getUTCDate() + 1)) {
    const y = cur.getUTCFullYear(), m = cur.getUTCMonth(), d = cur.getUTCDate();
    if (isWeekendUTC(y, m, d) || isMandatoryHoliday(m, d)) continue;
    perMonth.set(y + '-' + m, (perMonth.get(y + '-' + m) || 0) + 1);
  }
  let total = 0;
  for (const [key, days] of perMonth) {
    const [y, m] = key.split('-').map(Number);
    const monthWorking = countEligibleDays(y, m, 1, daysInMonth(y, m));
    if (monthWorking > 0) total += (gross / monthWorking) * days;
  }
  return Math.round(total);
}

// TDS applies only when TDS was already deducted from the employee's Net
// Payable in the month before their LWD month (PMS Net Payable Details).
function isTdsApplicable(rec) {
  const prev = rec.settlement && rec.settlement.previousMonthDues;
  return !!(rec.lwd && prev && (Number(prev.tds) > 0 || Number(prev.priorTds) > 0));
}

// PLI/incentive is only confirmed for Sales employees. Their details go to the
// PLI contact 3 days before LWD (and stay open until LWD) for the final amount.
const PLI_LEAD_DAYS = 3;

function isSalesEmployee(rec) {
  return String(rec.department || '').trim().toLowerCase() === 'sales';
}

function shiftYmd(ymd, days) {
  const [y, m, d] = ymd.split('-').map(Number);
  return new Date(Date.UTC(y, m - 1, d + days)).toISOString().slice(0, 10);
}

// `shareFrom` is the first day the PLI details go out; `windowOpen` is true from
// then until LWD itself (people whose LWD already passed are not auto-shared).
function pliShareWindow(rec, today) {
  if (!rec.lwd) return { shareFrom: '', windowOpen: false, lwdPassed: false };
  const shareFrom = shiftYmd(rec.lwd, -PLI_LEAD_DAYS);
  return { shareFrom, windowOpen: today >= shareFrom && today <= rec.lwd, lwdPassed: today > rec.lwd };
}

function indexToYm(idx) {
  return `${Math.floor(idx / 12)}-${String((idx % 12) + 1).padStart(2, '0')}`;
}

// First month the TDS sheet covers: April of the financial year containing the
// LWD, or the joining month if the employee joined later in that year.
function tdsCalcStartIndex(rec) {
  const [y, m] = rec.lwd.split('-').map(Number);
  let startIdx = (m >= 4 ? y : y - 1) * 12 + 3;
  const doj = rec.settlement && rec.settlement.doj;
  if (doj && monthIndex(doj) > startIdx) startIdx = monthIndex(doj);
  return Math.min(startIdx, monthIndex(rec.lwd));
}

// Month-by-month TDS working sheet (April -> LWD month). Per month:
// Basic = Gross/2, HRA = Basic/2, Other = Gross - Basic - HRA, PF = EPF.
// The LWD month is pro-rated by Present Days / Working Days (same basis as the
// main settlement salary). `tdsByYm` maps 'YYYY-MM' -> TDS already deducted.
function computeTdsCalc(rec, tdsByYm) {
  if (!isTdsApplicable(rec)) {
    const prev = (rec.settlement && rec.settlement.previousMonthDues) || {};
    return { applicable: false, previousMonth: prev.month || '', priorMonth: prev.priorMonth || '' };
  }
  const gross = Number(rec.comp.grossSalary) || 0;
  const epf = Number(rec.comp.epf) || 0;
  const working = Number(rec.comp.workingDays) || 0;
  const present = Number(rec.comp.presentDays) || 0;
  const startIdx = tdsCalcStartIndex(rec);
  const lwdIdx = monthIndex(rec.lwd);
  const byYm = tdsByYm || {};

  const columns = [];
  for (let idx = startIdx; idx <= lwdIdx; idx++) {
    const isLast = idx === lwdIdx;
    const ym = indexToYm(idx);
    const monthGross = isLast ? (working > 0 ? Math.round((gross * present) / working) : 0) : gross;
    const basic = Math.round(monthGross / 2);
    const hra = Math.round(basic / 2);
    columns.push({
      ym,
      label: MONTH_NAMES[idx % 12],
      isLast,
      basic,
      hra,
      other: monthGross - basic - hra,
      pf: isLast ? (working > 0 ? Math.round((pfForMonth(epf, ym) * present) / working) : 0) : pfForMonth(epf, ym),
      tds: isLast ? null : (byYm[ym] != null ? Number(byYm[ym]) : null),
    });
  }
  const sum = (key) => columns.reduce((t, c) => t + (Number(c[key]) || 0), 0);
  const totals = { basic: sum('basic'), hra: sum('hra'), other: sum('other'), pf: sum('pf'), tds: sum('tds') };
  return {
    applicable: true,
    gross,
    epf,
    columns,
    totals,
    net: { basic: totals.basic - totals.pf, hra: totals.hra, other: totals.other },
  };
}

module.exports = { calc, recStatus, recSla, daysBetween, workingGapDays, settlementCalc, settlementMonthLabels, computeWorkingPresentDays, computeSalarySplit, monthNameOf, computeGratuity, computeNoticePay, isTdsApplicable, tdsCalcStartIndex, computeTdsCalc, monthIndex, isSalesEmployee, pliShareWindow, pfForMonth, pfMonthsForLwd, PF_NEW_MONTHLY, PF_NEW_FROM, GRATUITY_MIN_YEARS, tenureYearsBetween };
