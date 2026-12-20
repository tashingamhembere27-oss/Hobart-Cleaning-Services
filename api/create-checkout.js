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

  const base = PRICES[service] && PRICES[service][bed];
  if (!base) return res.status(400).json({ error: 'Unknown clean or home size' });
  if (!/^GIFT-[A-Z0-9]{6}$/.test(ref)) return res.status(400).json({ error: 'Bad reference' });

  const included = bed >= 3 ? 2 : 1;
  const extra = Math.max(0, bath - included);
  const extraStoreys = storeys - 1;

  const origin = String(req.headers.origin || '').replace(/\/$/, '');
  const SITE = ALLOWED.includes(origin) ? origin : DEFAULT_SITE;

  const p = new URLSearchParams();
  p.set('mode', 'payment');
  p.set('success_url', SITE + '/gift.html?paid=1');
  p.set('cancel_url', SITE + '/gift.html');
  p.set('client_reference_id', ref);
  p.set('line_items[0][quantity]', '1');
  p.set('line_items[0][price_data][currency]', 'aud');
  p.set('line_items[0][price_data][unit_amount]', String(Math.round(base * 100)));
  p.set('line_items[0][price_data][product_data][name]', 'Gift: ' + NAMES[service] + ', ' + BEDS[bed]);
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
