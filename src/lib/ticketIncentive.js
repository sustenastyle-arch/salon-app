// New-client ticket sale incentive, shared by PayrollTab (each staff member's payroll rows and
// Excel) and scripts/ticket-incentive.mjs (the summary Excel for the payroll office), so the two
// can never disagree.
//
// Rule (owner, 2026-11-15): when a NEW client (customerType NL or NT, traveler or local) buys a
// ticket package, the staff get `rate` × the package price (after discounts, tip excluded). If
// several staff treated that client that day, it's split by the minutes each one spent on the
// client across all of that day's cards: body, machine, a facial by someone else, add-ons. A card
// with one staff member and no machine therapist means that person did the whole course alone.

// Add a campaign here to turn the incentive on for another period.
export const TICKET_INCENTIVE_CAMPAIGNS = [
  { start: "2026-11-01", end: "2026-11-30", rate: 0.05, label: "November 2026 new-client ticket incentive" },
];

// Owner, 2026-11-17: a client who comes back and buys within a month of their first visit still
// counts as a new-client sale, and the incentive goes to the staff of that FIRST visit (split by
// their minutes that day), not to whoever treated them on the day they bought.
export const FIRST_VISIT_WINDOW_DAYS = 30;

// Sales the automatic rule can't see by itself, e.g. a couple sharing one ticket: credit the
// minutes spent on all of `creditClients` on `creditDate`. `minutes` ({ staff: mins }) replaces
// the saved minutes when the owner decides the split by hand.
export const TICKET_INCENTIVE_CREDITS = [
  // Owner: split as if each did one 90-min session of the ticket (the first visits were 75/60).
  { date: "2026-11-17", client: "Matt Hickson", creditDate: "2026-10-27", creditClients: ["Matt Hickson", "Raychel Hamado"],
    minutes: { Hiromi: 90, Megumi: 90 },
    note: "couple sharing one IP-90-5, split as one 90-min session each (Hiromi: Matt, Megumi: Raychel)" },
  // Owner, 2026-11-30: Jane Son came with Grace Fetterman (Mai, 9:15) as a pair, so Megumi and Mai split it.
  { date: "2026-11-17", client: "Jane Son", creditDate: "2026-11-17", creditClients: ["Jane Son", "Grace Fetterman"],
    note: "pair with Grace Fetterman (Megumi: Jane, Mai: Grace)" },
];

// Tickets paid with a discounted gift card: the sheet records the list price (that's what came off
// the card), but the incentive is on what the client actually paid (owner, 2026-11-30). `amount`
// replaces the sheet's amount for that one sale.
export const TICKET_INCENTIVE_PAID_AMOUNTS = [
  // Gift card …1934: $1,643 of value bought for $1,458.70 (×0.88783), spread over both tickets.
  { date: "2026-11-29", client: "Andrea Tinocoharo", ticket: "IP-90-3", amount: 401.30, note: "gift card $1,643 bought for $1,458.70: $452 × 0.8878" },
  { date: "2026-11-29", client: "Andrea Tinocoharo", ticket: "WL-75-5", amount: 814.14, note: "gift card $1,643 bought for $1,458.70: $917 × 0.8878" },
];

const n = (x) => Number(x || 0);
const r2 = (x) => Math.round(x * 100) / 100;
const norm = (s) => (s || "").toLowerCase().trim().replace(/\s+/g, " ");
const isWeightLoss = (s) => /weight\s*loss/i.test(s || "");

export const campaignFor = (date) => TICKET_INCENTIVE_CAMPAIGNS.find(c => date >= c.start && date <= c.end) || null;
export const periodHasCampaign = (start, end) => TICKET_INCENTIVE_CAMPAIGNS.some(c => c.start <= end && c.end >= start);

// Ticket package sales on one appointment card: a same-day ticket (bought and first session used
// on the spot) and/or a new ticket bought for later visits.
export function ticketSalesOf(a) {
  const out = [];
  if (a.isCavSlot || a.isStaffPractice) return out;
  if (a.isSameDayTicket && n(a.packagePrice) > 0) out.push({ ticket: a.ticketMenu || "", amount: n(a.packagePrice), tip: n(a.packageTip ?? a.tip) });
  if ((a.purchaseTags || []).includes("newTicket") && n(a.newTicketAmount) > 0) out.push({ ticket: a.newTicketMenu || "", amount: n(a.newTicketAmount), tip: n(a.newTicketTip) });
  return out;
}

// Minutes each staff member spent on this client on this day. Each part is
// { kind: "body" | "machine" | "service" | "addon" | "addonMachine", name, mins }.
export function minutesByStaff(day, clientName) {
  const client = norm(clientName);
  const appts = day.appointments || [];
  const byId = Object.fromEntries(appts.map(a => [a.id, a]));
  const staff = {};
  const add = (t, part) => { if (t && part.mins > 0) (staff[t] ||= []).push(part); };
  for (const a of appts) {
    if (norm(a.clientName) !== client) continue;
    if (a.isCavSlot) {
      const parent = byId[a.parentId];
      // Weight Loss machine time is always 40 min (older machine slots were saved as 15).
      add(a.therapist, { kind: "machine", name: parent?.serviceName || "", mins: parent && isWeightLoss(parent.serviceName) ? 40 : n(a.duration) || 15 });
      continue;
    }
    const name = (a.serviceName || "").replace(/\s*[(（].*$/, "").trim();
    add(a.therapist, { kind: a.cavTherapist ? "body" : "service", name, mins: n(a.duration) });
    for (const x of a.addons || []) {
      const t = x.therapist || a.therapist;
      if (x.hasCav && x.cavTherapist) {
        add(t, { kind: "addon", name: x.serviceName || "", mins: n(x.duration) - n(x.cavMins) });
        add(x.cavTherapist, { kind: "addonMachine", name: x.serviceName || "", mins: n(x.cavMins) });
      } else add(t, { kind: "addon", name: x.serviceName || "", mins: n(x.duration) });
    }
  }
  return Object.entries(staff).map(([t, parts]) => ({ t, parts, mins: parts.reduce((s, p) => s + p.mins, 0) }));
}

const addDays = (date, n) => { const d = new Date(date + "T12:00:00Z"); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); };

// The day (within FIRST_VISIT_WINDOW_DAYS before `date`) this client came as a new client, or null.
function firstVisitWithin(days, date, clientName) {
  const client = norm(clientName), from = addDays(date, -FIRST_VISIT_WINDOW_DAYS);
  return Object.keys(days).filter(d => d >= from && d < date).sort()
    .find(d => (days[d]?.appointments || []).some(a => !a.isCavSlot && !a.isStaffPractice && norm(a.clientName) === client && ["NL", "NT"].includes(a.customerType))) || null;
}

// Combined minutes per staff member for several clients on one day.
function minutesForClients(day, clients) {
  const merged = {};
  for (const c of clients) for (const x of minutesByStaff(day, c)) {
    const m = (merged[x.t] ||= { t: x.t, parts: [], mins: 0 });
    m.parts.push(...x.parts); m.mins += x.mins;
  }
  return Object.values(merged);
}

// Every ticket sale in [start, end] that falls inside a campaign, split per staff member.
// `days` maps "YYYY-MM-DD" → that day's saved blob, and should reach FIRST_VISIT_WINDOW_DAYS
// before `start` so a return-within-a-month sale can find the first visit. Sales by repeat
// clients come back in `excluded` (with the client's type) so a report can list what didn't
// count and why. A sale credited to an earlier visit has `creditDate` (and `creditNote`).
export function computeTicketIncentives(days, start, end) {
  const sales = [], excluded = [];
  for (const date of Object.keys(days).filter(d => d >= start && d <= end).sort()) {
    const campaign = campaignFor(date);
    if (!campaign) continue;
    // A ticket bought at the desk with no treatment that day (the standalone ticket purchase
    // section) is a sale too. It has no card that day, so it can only count through a new-client
    // visit within FIRST_VISIT_WINDOW_DAYS (or a same-day new-client card).
    const standalone = (days[date]?.ticketPurchases || []).filter(t => n(t.amount) > 0).map(t => {
      const sameDay = (days[date]?.appointments || []).find(a => !a.isCavSlot && norm(a.clientName) === norm(t.clientName));
      return { clientName: t.clientName, customerType: sameDay?.customerType || "", standalone: true,
        sales: [{ ticket: t.ticketMenu || "", amount: n(t.amount), tip: n(t.tip) }] };
    });
    for (const a of [...(days[date]?.appointments || []), ...standalone]) {
      for (const sale0 of a.standalone ? a.sales : ticketSalesOf(a)) {
        const paid = TICKET_INCENTIVE_PAID_AMOUNTS.find(p => p.date === date && norm(p.client) === norm(a.clientName) && p.ticket === sale0.ticket);
        const sale = paid ? { ...sale0, amount: paid.amount, listAmount: sale0.amount, paidNote: paid.note } : sale0;
        const base = { date, client: (a.clientName || "").trim(), customerType: a.customerType || "", ...sale };
        const override = TICKET_INCENTIVE_CREDITS.find(o => o.date === date && norm(o.client) === norm(a.clientName));
        let staff, creditDate = null, creditNote = "";
        if (override) {
          creditDate = override.creditDate; creditNote = override.note || "";
          staff = override.minutes
            ? Object.entries(override.minutes).map(([t, mins]) => ({ t, mins, parts: [{ kind: "service", name: "set by owner", mins }] }))
            : days[creditDate] ? minutesForClients(days[creditDate], override.creditClients) : [];
        } else if (["NL", "NT"].includes(a.customerType)) {
          staff = minutesByStaff(days[date], a.clientName);
        } else if ((creditDate = firstVisitWithin(days, date, a.clientName))) {
          creditNote = `bought within ${FIRST_VISIT_WINDOW_DAYS} days of first visit`;
          staff = minutesByStaff(days[creditDate], a.clientName);
        } else { excluded.push(base); continue; }
        if (!staff.length) { excluded.push({ ...base, creditDate, creditNote: `${creditNote} (no data for ${creditDate})` }); continue; }
        const totalMins = staff.reduce((s, x) => s + x.mins, 0);
        const pot = r2(sale.amount * campaign.rate);
        const shares = staff.map(x => ({ ...x, share: totalMins ? x.mins / totalMins : 1, amount: totalMins ? r2(pot * x.mins / totalMins) : pot }));
        // Put any rounding cent on the largest share so the shares add up to exactly `pot`.
        const diff = r2(pot - shares.reduce((s, x) => s + x.amount, 0));
        if (diff && shares.length) { const top = [...shares].sort((p, q) => q.mins - p.mins)[0]; top.amount = r2(top.amount + diff); }
        sales.push({ ...base, rate: campaign.rate, pot, totalMins, staff: shares, creditDate, creditNote });
      }
    }
  }
  return { sales, excluded };
}

// "Hiromi body 75 + Mikiko machine 15 of 90 min" style summary of how one sale was split.
export function describeSplit(sale) {
  const from = sale.creditDate ? ` (first visit ${+sale.creditDate.slice(5, 7)}/${+sale.creditDate.slice(8, 10)}${sale.creditNote ? `: ${sale.creditNote}` : ""})` : "";
  if (sale.staff.length === 1) return `${sale.staff[0].t} alone (100%)${from}`;
  const kind = (x) => x.parts.map(p => p.kind === "machine" || p.kind === "addonMachine" ? "machine" : p.kind === "body" ? "body" : p.name).join(" + ");
  return `${sale.staff.map(x => `${x.t} ${kind(x)} ${x.mins}min`).join(" / ")} of ${sale.totalMins}min${from}`;
}
