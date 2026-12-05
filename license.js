// Activation keys for the Access Ref app.
// A key is "ARG-<expiry>.<signature>", where the signature is Ed25519 over "ARG1|<phone id>|<expiry>"
// made with a private key that only exists on the seller's PC. This file holds the public half, which is safe to publish.
//
// Render environment settings:
//   LICENSE_REQUIRED=1    every sheet request must carry a valid key (leave unset while the free web app is still in use)
//   REVOKED_IDS=ID1,ID2   phone IDs whose keys stop working (for example a refund or a shared key)
const crypto = require('crypto');

const PUBLIC_KEY_HEX = '617c5fab41ce60910d3e989543a0fb4ac94bf2525166cd24fef44337d2d3a976';
const publicKey = crypto.createPublicKey({
  key: { kty: 'OKP', crv: 'Ed25519', x: Buffer.from(PUBLIC_KEY_HEX, 'hex').toString('base64url') },
  format: 'jwk',
});

function normId(id) { return String(id || '').replace(/[^0-9a-fA-F]/g, '').toUpperCase(); }

function revoked() {
  return new Set(String(process.env.REVOKED_IDS || '').split(',').map(normId).filter(Boolean));
}

function todayStamp() {
  // Compare in Nigeria time (UTC+1) so a key "until 30 June" works for all of 30 June there
  const d = new Date(Date.now() + 60 * 60 * 1000);
  return d.toISOString().slice(0, 10).replace(/-/g, '');
}

// Returns { ok: true, exp } or { ok: false, reason }
function checkKey(rawId, rawKey) {
  const id = normId(rawId);
  const key = String(rawKey || '').trim();
  if (!id || !key) return { ok: false, reason: 'missing' };
  const m = /^ARG-(0|\d{8})\.([A-Za-z0-9_-]{40,})$/.exec(key);
  if (!m) return { ok: false, reason: 'malformed' };
  const exp = m[1];
  let good = false;
  try {
    good = crypto.verify(null, Buffer.from('ARG1|' + id + '|' + exp), publicKey, Buffer.from(m[2], 'base64url'));
  } catch (e) { good = false; }
  if (!good) return { ok: false, reason: 'invalid' };
  if (exp !== '0' && todayStamp() > exp) return { ok: false, reason: 'expired' };
  if (revoked().has(id)) return { ok: false, reason: 'revoked' };
  return { ok: true, exp };
}

const MESSAGES = {
  missing: 'This app needs an activation key.',
  malformed: 'The activation key is not complete. Paste the whole key.',
  invalid: 'This activation key is not for this phone.',
  expired: 'This activation key has expired.',
  revoked: 'This activation key has been turned off. Contact the seller.',
};

// Express middleware for the sheet routes.
// Key sent: always checked. No key: allowed only while LICENSE_REQUIRED is not set (the free web app).
function requireLicense(req, res, next) {
  const id = req.query.dev || req.get('X-Device-Id');
  const key = req.query.lic || req.get('X-License-Key');
  if (!key && process.env.LICENSE_REQUIRED !== '1') return next();
  const r = checkKey(id, key);
  if (r.ok) return next();
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.status(403).send(MESSAGES[r.reason] || 'Activation key not accepted.');
}

module.exports = { checkKey, requireLicense, normId };
