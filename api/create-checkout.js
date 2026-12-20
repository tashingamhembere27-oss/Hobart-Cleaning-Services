// Vercel serverless function: POST /api/create-checkout
// Builds a Stripe Checkout Session for a gift clean. The price is worked out HERE (not in the browser),
// so nobody can change the amount. Needs one environment variable in Vercel: STRIPE_SECRET_KEY.

const DEFAULT_SITE = 'https://www.hobartcleaningservicestl.com';
// Send the buyer back to the same address they started on (the browser saves their gift details per address).
const ALLOWED = ['https://www.hobartcleaningservicestl.com', 'https://hobartcleaningservicestl.com', 'https://hobartcleaningservices.vercel.app'];
const EXTRA_BATHROOM = 30.9; // dollars, each extra bathroom
const EXTRA_STOREY = 40; // dollars, each storey above the first

// Gift prices in dollars (same as the table on gift.html)
const PRICES = {
  prem: { 0: 83, 1: 83, 2: 104, 3: 125, 4: 166 },
  deep: { 0: 145, 1: 145, 2: 187, 3: 228, 4: 290 },
  eol: { 1: 277, 2: 346, 3: 414, 4: 621 },
};
// The booking details ride along inside the Stripe session (as metadata). The booking is only written to the
// calendar and sheet by api/stripe-webhook.js once Stripe confirms the payment.
const CHUNK = 450;
const MAX_CHUNKS = 40;
function cleanBooking(src, ref) {
  const out = {};
  const keep = ['summary','service','size','frequency','name','phone','email','address','unit','postcode','date','time','home',
    'notes','recipientEmail','sendAt','giftWhat','buyer','buyerPhone','buyerEmail','cardMessage','cardDesign'];
  for (const k of keep) out[k] = String(src[k] == null ? '' : src[k]).slice(0, k === 'notes' || k === 'cardMessage' ? 800 : 300);
  out.hours = Math.min(Math.max(Number(src.hours) || 3, 1), 12);
  out.price = 0; out.code = ref; out.extras = ''; out.parking = ''; out.waitlist = false;
  out.type = 'booking'; out.gift = true; out.giftref = ref;
  return out;
}

const GIFT_FROM = '2027-01-01', GIFT_TO = '2027-01-31'; // gift cleans can only be booked in this window
const APPS_URL = 'https://script.google.com/macros/s/AKfycbyrgNFM8Hb78SoXJUI5UB7cyWppwiwVR_qr7QuLyn7TY5YYcu9nMZ8WRc0_F9FCkIp1/exec';
const APPS_TOKEN = 'hcs-2815c361ca0e8eba';
const BUFFER_MIN = 30;

// Epoch ms for a wall-clock date and time in Hobart.
function hobartMs(d, t) {
  const [y, m, dd] = d.split('-').map(Number), [h, mi] = t.split(':').map(Number), guess = Date.UTC(y, m - 1, dd, h, mi);
  const fmt = new Intl.DateTimeFormat('en-US', { timeZone: 'Australia/Hobart', hourCycle: 'h23', year: 'numeric', month: 'numeric', day: 'numeric', hour: 'numeric', minute: 'numeric' });
  const off = ts => { const p = fmt.formatToParts(new Date(ts)).reduce((a, x) => (a[x.type] = +x.value, a), {}); return Date.UTC(p.year, p.month - 1, p.day, p.hour, p.minute) - Math.floor(ts / 60000) * 60000; };
  return guess - off(guess - off(guess));
}

// True if the calendar says that time is already taken. If the calendar can't be reached we let it through
// (the booking is then flagged as a clash in the calendar instead).
async function slotTaken(date, time, hours) {
  try {
    const r = await fetch(APPS_URL + '?action=busy&token=' + encodeURIComponent(APPS_TOKEN));
    const j = await r.json();
    const s = hobartMs(date, time), e = s + hours * 3600000, buf = BUFFER_MIN * 60000;
    return (j.busy || []).some(x => s < x.e + buf && e > x.s - buf);
  } catch (err) { return false; }
}

const NAMES = { prem: 'Premium house clean', deep: 'Spring / deep clean', eol: 'End of lease clean' };
const BEDS = { 0: 'Studio', 1: '1 bedroom', 2: '2 bedrooms', 3: '3 bedrooms', 4: '4 bedrooms' };

module.exports = async (req, res) => {
  res.setHeader('Cache-Control', 'no-store');
  if (req.method !== 'POST') return res.status(405).json({ error: 'POST only' });

  const key = process.env.STRIPE_SECRET_KEY;
  if (!key) return res.status(500).json({ error: 'Payments are not switched on yet' });

  let b = req.body;
  if (typeof b === 'string') { try { b = JSON.parse(b); } catch (e) { b = {}; } }
  b = b || {};

  const service = String(b.service || '');
  const bed = Number(b.bed);
  const bath = Math.min(Math.max(Math.floor(Number(b.bath) || 1), 1), 4);
  const storeys = Math.min(Math.max(Math.floor(Number(b.storeys) || 1), 1), 3);
  const ref = String(b.ref || '');
  const email = String(b.email || '').trim();

  const booking = b.booking && typeof b.booking === 'object' ? b.booking : null;
  if (!booking) return res.status(400).json({ error: 'Missing booking details' });
  if (booking.hp) return res.status(400).json({ error: 'Rejected' });

  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(booking.date || '')) || booking.date < GIFT_FROM || booking.date > GIFT_TO)
    return res.status(400).json({ error: 'Gift cleans are booked for January 2027. Please pick a date in January.' });
  const tm = String(booking.time || '');
  if (!/^\d{2}:\d{2}$/.test(tm)) return res.status(400).json({ error: 'Bad time' });
  if (await slotTaken(booking.date, tm, Math.min(Math.max(Number(booking.hours) || 3, 1), 12)))
    return res.status(409).json({ error: 'Sorry, that time has just been taken. Please pick another time.' });

  const base = PRICES[service] && PRICES[service][bed];
  if (!base) return res.status(400).json({ error: 'Unknown clean or home size' });
  if (!/^GIFT-[A-Z0-9]{6}$/.test(ref)) return res.status(400).json({ error: 'Bad reference' });

  // Discount code field. XMAS26 is display-only (the Christmas price is already applied).
  // A private test code, set in Vercel as TEST_CODE, charges 50 cents. Remove TEST_CODE in Vercel to switch it off.
  const code = String(b.code || '').trim().toUpperCase();
  const secret = String(process.env.TEST_CODE || '').trim().toUpperCase();
  const testMode = !!secret && code === secret;
  if (code && code !== 'XMAS26' && !testMode) return res.status(400).json({ error: "That discount code isn't valid." });

  const included = bed >= 3 ? 2 : 1;
  const extra = testMode ? 0 : Math.max(0, bath - included);
  const extraStoreys = testMode ? 0 : storeys - 1;

  const origin = String(req.headers.origin || '').replace(/\/$/, '');
  const SITE = ALLOWED.includes(origin) ? origin : DEFAULT_SITE;

  const p = new URLSearchParams();
  p.set('mode', 'payment');
  p.set('success_url', SITE + '/gift.html?paid=1');
  p.set('cancel_url', SITE + '/gift.html');
  p.set('client_reference_id', ref);
  p.set('line_items[0][quantity]', '1');
  p.set('line_items[0][price_data][currency]', 'aud');
  p.set('line_items[0][price_data][unit_amount]', String(testMode ? 50 : Math.round(base * 100)));
  p.set('line_items[0][price_data][product_data][name]', (testMode ? 'TEST (50c) ' : '') + 'Gift: ' + NAMES[service] + ', ' + BEDS[bed]);
  let li = 1;
  if (extra) {
    p.set('line_items[' + li + '][quantity]', String(extra));
    p.set('line_items[' + li + '][price_data][currency]', 'aud');
    p.set('line_items[' + li + '][price_data][unit_amount]', String(Math.round(EXTRA_BATHROOM * 100)));
    p.set('line_items[' + li + '][price_data][product_data][name]', 'Extra bathroom');
    li++;
  }
  if (extraStoreys) {
    p.set('line_items[' + li + '][quantity]', String(extraStoreys));
    p.set('line_items[' + li + '][price_data][currency]', 'aud');
    p.set('line_items[' + li + '][price_data][unit_amount]', String(Math.round(EXTRA_STOREY * 100)));
    p.set('line_items[' + li + '][price_data][product_data][name]', 'Extra storey');
  }
  p.set('payment_intent_data[description]', 'Gift clean ' + ref + ' from ' + String(b.name || '').slice(0, 60) + ' for ' + String(b.recipient || '').slice(0, 60));
  p.set('payment_intent_data[metadata][gift_ref]', ref);
  p.set('metadata[gift_ref]', ref);
  const json = JSON.stringify(cleanBooking(booking, ref));
  const chunks = json.match(new RegExp('[\\s\\S]{1,' + CHUNK + '}', 'g')) || [];
  if (chunks.length > MAX_CHUNKS) return res.status(400).json({ error: 'Booking details too long' });
  chunks.forEach((part, i) => p.set('metadata[b' + i + ']', part));

  try {
    // Make a Stripe customer with the buyer's name, email and mobile so they show on the payment and receipt.
    const name = String(b.name || '').trim().slice(0, 100);
    const phone = String(b.phone || '').trim().slice(0, 30);
    const validEmail = /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email);
    let customerId = '';
    try {
      const c = new URLSearchParams();
      if (name) c.set('name', name);
      if (validEmail) c.set('email', email);
      if (phone) c.set('phone', phone);
      c.set('metadata[gift_ref]', ref);
      const cr = await fetch('https://api.stripe.com/v1/customers', {
        method: 'POST',
        headers: { Authorization: 'Bearer ' + key, 'Content-Type': 'application/x-www-form-urlencoded' },
        body: c.toString(),
      });
      const cj = await cr.json();
      if (cr.ok && cj.id) customerId = cj.id;
    } catch (e) { /* carry on without a customer record */ }
    if (customerId) p.set('customer', customerId);
    else if (validEmail) p.set('customer_email', email);
    if (name) p.set('payment_intent_data[metadata][buyer_name]', name);

    const r = await fetch('https://api.stripe.com/v1/checkout/sessions', {
      method: 'POST',
      headers: { Authorization: 'Bearer ' + key, 'Content-Type': 'application/x-www-form-urlencoded' },
      body: p.toString(),
    });
    const j = await r.json();
    if (!r.ok || !j.url) return res.status(502).json({ error: (j.error && j.error.message) || 'Stripe error' });
    return res.status(200).json({ url: j.url });
  } catch (e) {
    return res.status(502).json({ error: 'Could not reach Stripe' });
  }
};
