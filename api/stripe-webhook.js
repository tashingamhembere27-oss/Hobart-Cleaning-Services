// Vercel serverless function: POST /api/stripe-webhook
// Stripe calls this when a gift payment succeeds. Only then is the booking written to the calendar and sheets
// (through the Apps Script web app) and the gift marked Paid. Needs two environment variables in Vercel:
//   STRIPE_WEBHOOK_SECRET  (starts with whsec_, from Stripe: Developers > Webhooks)
//   APPS_PAID_KEY          (the PAID_KEY value near the top of Code.gs)

const crypto = require('crypto');

const APPS_URL = 'https://script.google.com/macros/s/AKfycbyrgNFM8Hb78SoXJUI5UB7cyWppwiwVR_qr7QuLyn7TY5YYcu9nMZ8WRc0_F9FCkIp1/exec';
const APPS_TOKEN = 'hcs-2815c361ca0e8eba';

function readRaw(req) {
  return new Promise((resolve, reject) => {
    if (Buffer.isBuffer(req.body)) return resolve(req.body);
    if (typeof req.body === 'string') return resolve(Buffer.from(req.body));
    const parts = [];
    req.on('data', d => parts.push(Buffer.from(d)));
    req.on('end', () => resolve(Buffer.concat(parts)));
    req.on('error', reject);
  });
}

function verify(raw, header, secret) {
  const items = String(header || '').split(',').map(s => s.trim().split('='));
  const t = (items.find(i => i[0] === 't') || [])[1];
  const sigs = items.filter(i => i[0] === 'v1').map(i => i[1]);
  if (!t || !sigs.length) return false;
  if (Math.abs(Date.now() / 1000 - Number(t)) > 300) return false;   // older than 5 minutes: reject
  const expected = crypto.createHmac('sha256', secret).update(t + '.' + raw.toString('utf8')).digest('hex');
  return sigs.some(s => s.length === expected.length && crypto.timingSafeEqual(Buffer.from(s), Buffer.from(expected)));
}

module.exports = async (req, res) => {
  if (req.method !== 'POST') return res.status(405).send('POST only');
  const secret = process.env.STRIPE_WEBHOOK_SECRET;
  const paidKey = process.env.APPS_PAID_KEY;
  if (!secret || !paidKey) return res.status(500).send('Webhook is not set up yet');

  const raw = await readRaw(req);
  if (!verify(raw, req.headers['stripe-signature'], secret)) return res.status(400).send('Bad signature');

  let event;
  try { event = JSON.parse(raw.toString('utf8')); } catch (e) { return res.status(400).send('Bad JSON'); }
  if (event.type !== 'checkout.session.completed' && event.type !== 'checkout.session.async_payment_succeeded') return res.status(200).send('ignored');

  const session = (event.data && event.data.object) || {};
  if (session.payment_status !== 'paid') return res.status(200).send('not paid yet');
  const meta = session.metadata || {};
  if (!meta.gift_ref) return res.status(200).send('not a gift');

  let json = '';
  for (let i = 0; meta['b' + i] !== undefined; i++) json += meta['b' + i];
  let booking;
  try { booking = JSON.parse(json); } catch (e) { return res.status(500).send('Could not read booking details'); }

  booking.token = APPS_TOKEN;
  booking.paidKey = paidKey;
  booking.giftref = meta.gift_ref;
  booking.giftPaid = (session.amount_total || 0) / 100;   // what Stripe actually took

  try {
    const r = await fetch(APPS_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain' }, body: JSON.stringify(booking), redirect: 'follow' });
    const text = (await r.text()).trim();
    if (r.ok && text === 'ok') return res.status(200).send('recorded');
    return res.status(500).send('Apps Script said: ' + text.slice(0, 100));   // Stripe will try again
  } catch (e) {
    return res.status(500).send('Could not reach Apps Script');
  }
};

// Stripe's signature needs the untouched request body.
module.exports.config = { api: { bodyParser: false } };
