// Shared between the in-app monthly report export (exportSalesReportXlsx in
// spa-daily-sheet.jsx) and scripts/sync-day-to-report.mjs, which patches confirmed days
// directly into the owner's hand-formatted "Sales ReportYYYY NEW.xlsx" on the Desktop —
// both need the exact same per-day cash/card/tip breakdown, so it lives here once instead
// of being hand-duplicated (the export script had already drifted from the in-app 📊集計
// tab twice before this was consolidated — see git history on this file's predecessor).

export const REFERRAL_SOURCES = ["Google / Website", "Google Map", "Instagram", "Yelp", "紹介"];

const r2 = (n) => Math.round(n * 100) / 100;

// Inline 物販購入 (within an appointment) supports multiple products in the same visit — the first
// item lives directly on the appointment (retailProductName/retailPurchaseAmount/...), any further
// items live in extraRetailItems[] so existing saved appointments (single item) keep working as-is.
export const getRetailItems = (a) => {
  const items = [];
  if (Number(a.retailPurchaseAmount || 0) > 0 || a.retailProductName) {
    items.push({ productName: a.retailProductName || "", amount: Number(a.retailPurchaseAmount || 0), paymentType: a.retailPurchasePaymentType, sellers: a.retailSellers, quantity: a.retailQuantity });
  }
  (a.extraRetailItems || []).forEach(it => {
    if (Number(it.amount || 0) > 0 || it.productName) items.push(it);
  });
  return items;
};

// 社販 (staff self-purchase) — same pattern as getRetailItems: first item lives directly on the
// record (productName/amount/paymentType), further items live in extraItems[].
export const getStaffPurchaseItems = (sp) => {
  const items = [];
  if (Number(sp.amount || 0) > 0 || sp.productName) {
    items.push({ productName: sp.productName || "", amount: Number(sp.amount || 0), paymentType: sp.paymentType });
  }
  (sp.extraItems || []).forEach(it => {
    if (Number(it.amount || 0) > 0 || it.productName) items.push(it);
  });
  return items;
};

// Per-day cash/card/tip/clients breakdown used by the monthly sales report — both the in-app
// export and the local Excel-patch script call this so the two can never silently diverge.
export function computeDayTotals(data) {
  const appts = (data.appointments || []).filter(a => !a.isCavSlot);
  // The machine (cav) therapist's own portion of a split visit lives on its own isCavSlot
  // row (price/tip fields hold the cav amounts) — must be folded into today's cash/card
  // totals same as the body side, or a cav-split visit's cav earnings go missing from the
  // monthly report entirely (this was a real bug: matched the in-app 📊集計 tab's own
  // cavSlotAppts handling, which the export here had never mirrored).
  const cavSlotAppts = (data.appointments || []).filter(a => a.isCavSlot && !a.isTicket && !a.isGiftCard && !a.isPromo);
  const retails = data.retails || [];
  const refunds = data.refunds || [];
  const forgottenTips = data.forgottenTips || [];
  // Staff self-purchases (社販) are a real sale (the salon is still paid for the product) and
  // the in-app 📊集計 tab already folds them into its cash/card product totals — this export
  // hadn't mirrored that, so a day with a staff purchase reported a lower total here than the
  // tab's own "Today's GRAND TOTAL" for the same day.
  const staffPurchaseItems = (data.staffPurchases || []).flatMap(sp => getStaffPurchaseItems(sp));
  const spCash = staffPurchaseItems.filter(it => it.paymentType === "cash").reduce((s, it) => s + Number(it.amount || 0), 0);
  const spCard = staffPurchaseItems.filter(it => it.paymentType === "card").reduce((s, it) => s + Number(it.amount || 0), 0);
  // Ticket-sale amount = service + tip combined (the sale's full customer-facing price), not
  // just the service/payroll-split portion — matches the email report's own convention.
  const ticketSaleEvents = [];
  const localVisitEvents = [];
  appts.forEach(a => {
    const therapists = a.cavTherapist ? [{ name: a.therapist, share: 0.5 }, { name: a.cavTherapist, share: 0.5 }] : [{ name: a.therapist, share: 1 }];
    const hasTicketSale = (a.isSameDayTicket && Number(a.packagePrice || 0) > 0) || ((a.purchaseTags || []).includes("newTicket") && Number(a.newTicketAmount || 0) > 0);
    if (a.isSameDayTicket && Number(a.packagePrice || 0) > 0) {
      ticketSaleEvents.push({ clientName: a.clientName, amount: Number(a.packagePrice) + Number(a.packageTip ?? a.tip ?? 0), customerType: a.customerType, referralSource: a.referralSource, therapists });
    }
    if ((a.purchaseTags || []).includes("newTicket") && Number(a.newTicketAmount || 0) > 0) {
      ticketSaleEvents.push({ clientName: a.clientName, amount: Number(a.newTicketAmount) + Number(a.newTicketTip || 0), customerType: a.customerType, referralSource: a.referralSource, therapists });
    }
    if (a.customerType === "RL" || a.customerType === "NL") {
      localVisitEvents.push({ therapists: therapists.map(th => th.name), hasTicketSale });
    }
  });
  (data.ticketPurchases || []).forEach(tp => {
    if (Number(tp.amount || 0) <= 0) return;
    ticketSaleEvents.push({ clientName: tp.clientName, amount: Number(tp.amount) + Number(tp.tip || 0), customerType: undefined, referralSource: undefined, therapists: [] });
  });
  const deposits = data.deposits || [];
  // Ticket package purchases can come from two different places: a standalone entry in the
  // `ticketPurchases` array, or an inline "newTicket" purchaseTag bundled onto a same-visit
  // appointment (buying a new package while getting an unrelated regular service that day) —
  // neither was ever folded into this export's cash/card/tip totals, unlike the in-app 📊集計
  // tab (tpCash/tpCard/inlineNTCash/inlineNTCard there), so a day with either kind of ticket
  // sale silently under-reported its total here.
  const ticketPurchases = data.ticketPurchases || [];
  const tpCash = ticketPurchases.filter(tp => !tp.splitPayment && tp.paymentType === "cash").reduce((s,tp) => s + Number(tp.amount||0), 0)
    + ticketPurchases.filter(tp => tp.splitPayment).reduce((s,tp) => s + Number(tp.cashPortion||0), 0);
  const tpCard = ticketPurchases.filter(tp => !tp.splitPayment && tp.paymentType === "card").reduce((s,tp) => s + Number(tp.amount||0), 0)
    + ticketPurchases.filter(tp => tp.splitPayment).reduce((s,tp) => s + Number(tp.cardPortion||0), 0);
  // tpCash/tpCard above already skip paymentType "giftcard" (paid from a gift card: no money today).
  const tpTipCash = ticketPurchases.filter(tp => tp.tipPaymentType === "cash" || !tp.tipPaymentType).reduce((s,tp) => s + Number(tp.tip||0), 0);
  const tpTipCard = ticketPurchases.filter(tp => tp.tipPaymentType === "card").reduce((s,tp) => s + Number(tp.tip||0), 0);
  const inlineNewTicketAppts = appts.filter(a => (a.purchaseTags||[]).includes("newTicket"));
  const inlineNTCash = inlineNewTicketAppts.filter(a => !a.newTicketSplitPayment && a.newTicketPaymentType === "cash").reduce((s,a) => s + Number(a.newTicketAmount||0), 0)
    + inlineNewTicketAppts.filter(a => a.newTicketSplitPayment).reduce((s,a) => s + Number(a.newTicketCashPortion||0), 0);
  // A new ticket paid with a gift card ("giftcard") brings in no money today: the gift card sale
  // was already counted (🎁 Gift Card Sync). It still counts as a ticket sale (stats, incentive).
  const inlineNTCard = inlineNewTicketAppts.filter(a => !a.newTicketSplitPayment && a.newTicketPaymentType !== "cash" && a.newTicketPaymentType !== "giftcard").reduce((s,a) => s + Number(a.newTicketAmount||0), 0)
    + inlineNewTicketAppts.filter(a => a.newTicketSplitPayment).reduce((s,a) => s + Number(a.newTicketCardPortion||0), 0);
  const inlineNTTipCash = inlineNewTicketAppts.filter(a => a.newTicketTipPaymentType === "cash").reduce((s,a) => s + Number(a.newTicketTip||0), 0);
  const inlineNTTipCard = inlineNewTicketAppts.filter(a => a.newTicketTipPaymentType !== "cash" && a.newTicketTipPaymentType !== "giftcard").reduce((s,a) => s + Number(a.newTicketTip||0), 0);
  const refundServiceCash = refunds.filter(rf => rf.paymentType === "cash").reduce((s,rf) => s + Number(rf.serviceAmount||0), 0);
  const refundServiceCard = refunds.filter(rf => rf.paymentType === "card").reduce((s,rf) => s + Number(rf.serviceAmount||0), 0);
  const refundTipCash = refunds.filter(rf => rf.paymentType === "cash").reduce((s,rf) => s + Number(rf.tipAmount||0), 0);
  const refundTipCard = refunds.filter(rf => rf.paymentType === "card").reduce((s,rf) => s + Number(rf.tipAmount||0), 0);
  const forgottenServiceCash = forgottenTips.filter(ft => ft.paymentType === "cash").reduce((s,ft) => s + Number(ft.serviceAmount||0), 0);
  const forgottenServiceCard = forgottenTips.filter(ft => ft.paymentType === "card").reduce((s,ft) => s + Number(ft.serviceAmount||0), 0);
  const forgottenTipCash = forgottenTips.filter(ft => ft.paymentType === "cash").reduce((s,ft) => s + Number(ft.tipAmount||0), 0);
  const forgottenTipCard = forgottenTips.filter(ft => ft.paymentType === "card").reduce((s,ft) => s + Number(ft.tipAmount||0), 0);

  // Only count money actually received today: regular visits and same-day ticket purchases.
  // Excludes GC消化/PR無料 (no money received today) and pure ticket redemptions (already paid
  // for when the ticket bundle was originally purchased) — same rule as the 📊集計 tab.
  const revenueAppts = appts.filter(a => !a.isTicket && !a.isGiftCard && !a.isPromo);
  const sameDayTicketAppts = appts.filter(a => a.isTicket && a.isSameDayTicket && !a.isGiftCard && !a.isPromo);
  const pureTicketAppts = appts.filter(a => a.isTicket && !a.isSameDayTicket);
  // Addons explicitly marked "本日のお支払い" count as revenue; "前回の未消化分" don't (paid earlier).
  const revenueAddons = appts.flatMap(a => (a.addons || []).filter(ad => ad.countsAsRevenue === true));
  // A giftCardUsed amount was already collected as revenue on the (possibly earlier) day the gift
  // card was purchased/loaded, so it's excluded here too — same rule as the 📊集計 tab.
  const gcAlloc = (a) => {
    const gc = Number(a.giftCardUsed || 0);
    const svc = Number(a.price || 0);
    const tip = Number(a.tip || 0);
    const retail = (a.purchaseTags?.includes("retail")) ? getRetailItems(a).reduce((s, it) => s + Number(it.amount || 0), 0) : 0;
    const gcSvc = Math.min(gc, svc);
    // r2 avoids a floating-point artifact (e.g. 195.6 - 163 = 32.599999999999994) that would
    // otherwise leave a fractional-cent residual instead of a clean $0 — same fix already
    // applied to the equivalent gcAlloc in spa-daily-sheet.jsx.
    const gcTip = Math.min(r2(gc - gcSvc), tip);
    const gcRetail = Math.min(r2(gc - gcSvc - gcTip), retail);
    return { gcSvc, gcTip, gcRetail };
  };
  // A cav (machine) slot never carries its own giftCardUsed (only the parent/body appt does) —
  // same fix as spa-daily-sheet.jsx's gcAllocCav: allocates whatever's left of the parent's gift
  // card after covering the body's price+tip against the cav slot's own price+tip, so a gift
  // card covering the whole split visit doesn't leave the machine's share counting as new revenue.
  const apptByIdForGc = {};
  (data.appointments || []).forEach(a => { if (a.id) apptByIdForGc[a.id] = a; });
  const gcAllocCav = (cavAppt) => {
    const parent = cavAppt.parentId ? apptByIdForGc[cavAppt.parentId] : null;
    if (!parent) return { gcSvc: 0, gcTip: 0 };
    const gc = Number(parent.giftCardUsed || 0);
    const bodySvc = Number(parent.price || 0);
    const bodyTip = Number(parent.tip || 0);
    const remaining = Math.max(0, r2(gc - bodySvc - bodyTip));
    const svc = Number(cavAppt.price || 0);
    const tip = Number(cavAppt.tip || 0);
    const gcSvc = Math.min(remaining, svc);
    const gcTip = Math.min(r2(remaining - gcSvc), tip);
    return { gcSvc, gcTip };
  };
  // An add-on can also be paid from an existing gift card balance — same exclusion rule as
  // gcAlloc above, just against the add-on's own price/tip instead of the main service's.
  const addonGcAlloc = (ad) => {
    const gc = Number(ad.giftCardUsed || 0);
    const svc = Number(ad.price || 0);
    const tip = Number(ad.tip || 0);
    const gcSvc = Math.min(gc, svc);
    const gcTip = Math.min(gc - gcSvc, tip);
    return { gcSvc, gcTip };
  };
  // Retail sold inline during a visit (物販 tag on the appointment, up to 3 items via
  // getRetailItems) lives on the appointment record itself, not in the standalone `retails`
  // array — missed here entirely before this fix (matches the in-app 📊集計 tab's own
  // inlineRetailCash/inlineRetailCard handling).
  const inlineRetailAppts = appts.filter(a => (a.purchaseTags || []).includes("retail"));
  const retailCashCardSplit = (a) => {
    const items = getRetailItems(a);
    const itemsTotal = items.reduce((s, it) => s + Number(it.amount || 0), 0);
    const gcRetail = gcAlloc(a).gcRetail;
    let cash = 0, card = 0;
    items.forEach(it => {
      const amt = Number(it.amount || 0);
      const gcShare = itemsTotal > 0 ? gcRetail * amt / itemsTotal : 0;
      const net = Math.max(0, amt - gcShare);
      if (it.paymentType === "cash") cash += net; else card += net;
    });
    return { cash, card };
  };
  const inlineRetailCash = inlineRetailAppts.reduce((s,a) => s + retailCashCardSplit(a).cash, 0);
  const inlineRetailCard = inlineRetailAppts.reduce((s,a) => s + retailCashCardSplit(a).card, 0);
  const gcAllocPackage = (a) => {
    const gc = Number(a.giftCardUsed || 0);
    const svc = Number(a.packagePrice || 0);
    const tip = Number(a.packageTip ?? a.tip ?? 0);
    const gcSvc = Math.min(gc, svc);
    const gcTip = Math.min(r2(gc - gcSvc), tip);
    return { gcSvc, gcTip };
  };

  // Deposits, gift cards, and cancellation fees are money received today but not tied to a
  // service line item — the user wants them folded into the "Treatment" column, not "Product".
  const depositCash = deposits.filter(dep => dep.paymentType === "cash").reduce((s,dep) => s + Number(dep.amount||0), 0);
  const depositCard = deposits.filter(dep => dep.paymentType === "card").reduce((s,dep) => s + Number(dep.amount||0), 0);

  const cashTreatment = revenueAppts.filter(a => !a.svcSplitPayment && a.paymentType === "cash").reduce((s,a) => s + Number(a.price||0) - gcAlloc(a).gcSvc, 0)
    + revenueAppts.filter(a => a.svcSplitPayment).reduce((s,a) => s + Number(a.svcCashPortion||0), 0)
    + sameDayTicketAppts.filter(a => !a.packageSplitPayment && a.paymentType === "cash").reduce((s,a) => s + Number(a.packagePrice||0) - gcAllocPackage(a).gcSvc, 0)
    + sameDayTicketAppts.filter(a => a.packageSplitPayment).reduce((s,a) => s + Number(a.packageCashPortion||0), 0)
    + pureTicketAppts.filter(a => a.extraPricePaymentType === "cash").reduce((s,a) => s + Number(a.extraPrice||0), 0)
    + sameDayTicketAppts.filter(a => a.extraPricePaymentType === "cash").reduce((s,a) => s + Number(a.extraPrice||0), 0)
    + revenueAppts.filter(a => a.extraPricePaymentType === "cash").reduce((s,a) => s + Number(a.extraPrice||0), 0)
    + revenueAddons.filter(ad => ad.paymentType === "cash").reduce((s,ad) => s + Number(ad.price||0) - addonGcAlloc(ad).gcSvc, 0)
    + cavSlotAppts.filter(a => a.paymentType === "cash").reduce((s,a) => s + Math.max(0, Number(a.price||0) - gcAllocCav(a).gcSvc), 0)
    + depositCash
    + tpCash
    + inlineNTCash
    + forgottenServiceCash
    - refundServiceCash;
  const cashProduct = retails.filter(r => r.paymentType === "cash").reduce((s,r) => s + Number(r.price||0), 0) + inlineRetailCash + spCash;
  const cashTip = revenueAppts.filter(a => !a.tipSplitPayment && a.tipPaymentType === "cash").reduce((s,a) => s + Number(a.tip||0) - gcAlloc(a).gcTip, 0)
    + revenueAppts.filter(a => a.tipSplitPayment).reduce((s,a) => s + Number(a.tipCashPortion||0), 0)
    + sameDayTicketAppts.filter(a => a.tipPaymentType === "cash").reduce((s,a) => s + Number(a.packageTip ?? a.tip ?? 0) - gcAllocPackage(a).gcTip, 0)
    + pureTicketAppts.filter(a => a.extraTipPaymentType === "cash").reduce((s,a) => s + Number(a.extraTip||0), 0)
    + sameDayTicketAppts.filter(a => a.extraTipPaymentType === "cash").reduce((s,a) => s + Number(a.extraTip||0), 0)
    + revenueAppts.filter(a => a.extraTipPaymentType === "cash").reduce((s,a) => s + Number(a.extraTip||0), 0)
    + revenueAddons.filter(ad => ad.tipPaymentType === "cash").reduce((s,ad) => s + Number(ad.tip||0) - addonGcAlloc(ad).gcTip, 0)
    + cavSlotAppts.filter(a => a.tipPaymentType === "cash").reduce((s,a) => s + Math.max(0, Number(a.tip||0) - gcAllocCav(a).gcTip), 0)
    + tpTipCash
    + inlineNTTipCash
    + forgottenTipCash
    - refundTipCash;
  const cardTreatment = revenueAppts.filter(a => !a.svcSplitPayment && a.paymentType === "card").reduce((s,a) => s + Number(a.price||0) - gcAlloc(a).gcSvc, 0)
    + revenueAppts.filter(a => a.svcSplitPayment).reduce((s,a) => s + Number(a.svcCardPortion||0), 0)
    + sameDayTicketAppts.filter(a => !a.packageSplitPayment && a.paymentType === "card").reduce((s,a) => s + Number(a.packagePrice||0) - gcAllocPackage(a).gcSvc, 0)
    + sameDayTicketAppts.filter(a => a.packageSplitPayment).reduce((s,a) => s + Number(a.packageCardPortion||0), 0)
    + pureTicketAppts.filter(a => a.extraPricePaymentType === "card").reduce((s,a) => s + Number(a.extraPrice||0), 0)
    + sameDayTicketAppts.filter(a => a.extraPricePaymentType === "card").reduce((s,a) => s + Number(a.extraPrice||0), 0)
    + revenueAppts.filter(a => a.extraPricePaymentType === "card").reduce((s,a) => s + Number(a.extraPrice||0), 0)
    + revenueAddons.filter(ad => ad.paymentType !== "cash").reduce((s,ad) => s + Number(ad.price||0) - addonGcAlloc(ad).gcSvc, 0)
    + cavSlotAppts.filter(a => a.paymentType !== "cash").reduce((s,a) => s + Math.max(0, Number(a.price||0) - gcAllocCav(a).gcSvc), 0)
    + depositCard
    + tpCard
    + inlineNTCard
    + forgottenServiceCard
    - refundServiceCard;
  const cardProduct = retails.filter(r => r.paymentType === "card").reduce((s,r) => s + Number(r.price||0), 0) + inlineRetailCard + spCard;
  const cardTip = revenueAppts.filter(a => !a.tipSplitPayment && a.tipPaymentType === "card").reduce((s,a) => s + Number(a.tip||0) - gcAlloc(a).gcTip, 0)
    + revenueAppts.filter(a => a.tipSplitPayment).reduce((s,a) => s + Number(a.tipCardPortion||0), 0)
    + sameDayTicketAppts.filter(a => a.tipPaymentType === "card").reduce((s,a) => s + Number(a.packageTip ?? a.tip ?? 0) - gcAllocPackage(a).gcTip, 0)
    + pureTicketAppts.filter(a => a.extraTipPaymentType === "card").reduce((s,a) => s + Number(a.extraTip||0), 0)
    + sameDayTicketAppts.filter(a => a.extraTipPaymentType === "card").reduce((s,a) => s + Number(a.extraTip||0), 0)
    + revenueAppts.filter(a => a.extraTipPaymentType === "card").reduce((s,a) => s + Number(a.extraTip||0), 0)
    + revenueAddons.filter(ad => ad.tipPaymentType !== "cash").reduce((s,ad) => s + Number(ad.tip||0) - addonGcAlloc(ad).gcTip, 0)
    + cavSlotAppts.filter(a => a.tipPaymentType !== "cash").reduce((s,a) => s + Math.max(0, Number(a.tip||0) - gcAllocCav(a).gcTip), 0)
    + tpTipCard
    + inlineNTTipCard
    + forgottenTipCard
    - refundTipCard;
  const totalTip = revenueAppts.reduce((s,a) => s + Number(a.tip||0) - gcAlloc(a).gcTip, 0)
    + sameDayTicketAppts.reduce((s,a) => s + Number(a.packageTip ?? a.tip ?? 0) - gcAllocPackage(a).gcTip, 0)
    + pureTicketAppts.reduce((s,a) => s + Number(a.extraTip||0), 0)
    + sameDayTicketAppts.reduce((s,a) => s + Number(a.extraTip||0), 0)
    + revenueAppts.reduce((s,a) => s + Number(a.extraTip||0), 0)
    + revenueAddons.reduce((s,ad) => s + Number(ad.tip||0) - addonGcAlloc(ad).gcTip, 0)
    + cavSlotAppts.reduce((s,a) => s + Number(a.tip||0) - gcAllocCav(a).gcTip, 0)
    + tpTipCash + tpTipCard
    + inlineNTTipCash + inlineNTTipCard
    + forgottenTipCash + forgottenTipCard
    - refundTipCash - refundTipCard;
  const totalSales = cashTreatment + cashProduct + cardTreatment + cardProduct;
  const totalCash = cashTreatment + cashProduct;
  const totalCard = cardTreatment + cardProduct;
  // A 🧪 Staff Practice card is treatment sales but not a client (it has no customer type either,
  // so it's already out of rl/rt/nl/nt and the referral counts below).
  const clientAppts = appts.filter(a => !a.isStaffPractice);
  const clients = clientAppts.filter(a => !a.isTicket).length + clientAppts.filter(a => a.isTicket).length;

  return {
    totalSales,
    clients,
    cashTreatment: cashTreatment || "",
    cashProduct: cashProduct || "",
    totalCash: totalCash || "",
    cashTip: cashTip || "",
    cardTreatment: cardTreatment || "",
    cardProduct: cardProduct || "",
    totalCard: totalCard || "",
    cardTip: cardTip || "",
    totalTip: totalTip || "",
    grandTotal: totalSales + totalTip,
    rl: appts.filter(a => a.customerType === "RL").length,
    rt: appts.filter(a => a.customerType === "RT").length,
    nl: appts.filter(a => a.customerType === "NL").length,
    nt: appts.filter(a => a.customerType === "NT").length,
    referrals: REFERRAL_SOURCES.map(src => appts.filter(a => a.referralSource === src).length),
    // Ticket package sale details (client/amount/customer type/therapist split), for the daily
    // report email — covers both a standalone ticketPurchases entry and an inline newTicket sale.
    ticketSaleEvents,
  };
}

// Who gets an appointment's Extra Tip. `extraTip` is always the whole amount the client paid (what
// every total and the Square check count); `extraTip2` is the part of it that goes to
// `extraTipTherapist2`, and the first therapist keeps the rest. Only payroll cares about the split.
export function extraTipShares(a) {
  const total = Number(a.extraTip || 0);
  if (total <= 0) return [];
  const first = a.extraTipTherapist || a.therapist;
  const second = a.extraTipTherapist2;
  const share2 = second && second !== first ? Math.min(Number(a.extraTip2 || 0), total) : 0;
  if (share2 <= 0) return [{ t: first, tip: total, sharedWith: "" }];
  return [
    { t: first, tip: Math.round((total - share2) * 100) / 100, sharedWith: second },
    { t: second, tip: share2, sharedWith: first },
  ].filter(x => x.tip > 0);
}
