// Plataforma de assinatura: painel admin + API + arquivos do suplemento.
// Tudo roda em https://localhost:3000 (certificado de desenvolvimento do Office).
const express = require('express');
const fs = require('fs');
const path = require('path');
const https = require('https');

const PORT = process.env.PORT || 3000;
const DATA_FILE = path.join(__dirname, 'data.json');

const DEFAULT_TEMPLATE = `<table style="font-family:Arial,sans-serif;font-size:13px;color:#333;border-collapse:collapse">
  <tr>
    <td style="padding-right:12px;border-right:3px solid {{cor}}">
      <div style="font-size:16px;font-weight:bold;color:{{cor}}">{{nome}}</div>
      <div>{{cargo}} | {{empresa}}</div>
    </td>
    <td style="padding-left:12px">
      <div>Tel: {{telefone}}</div>
      <div>E-mail: {{email}}</div>
      <div>{{site}}</div>
    </td>
  </tr>
</table>`;

const DEFAULT_DATA = {
  fields: {
    nome: 'Seu Nome',
    cargo: 'Seu Cargo',
    empresa: 'Sua Empresa',
    telefone: '(11) 99999-9999',
    email: 'voce@empresa.com',
    site: 'www.empresa.com',
    cor: '#0b5cad'
  },
  template: DEFAULT_TEMPLATE,
  updatedAt: null
};

// Armazenamento: na Vercel o disco não persiste, então usa Redis (Upstash) via REST.
// Localmente, se não houver Redis configurado, usa o arquivo data.json.
const REDIS_URL = process.env.UPSTASH_REDIS_REST_URL || process.env.KV_REST_API_URL;
const REDIS_TOKEN = process.env.UPSTASH_REDIS_REST_TOKEN || process.env.KV_REST_API_TOKEN;
const REDIS_KEY = 'assinatura:config';

async function redis(command) {
  const r = await fetch(REDIS_URL, {
    method: 'POST',
    headers: { Authorization: `Bearer ${REDIS_TOKEN}`, 'Content-Type': 'application/json' },
    body: JSON.stringify(command)
  });
  const j = await r.json();
  if (!r.ok || j.error) throw new Error(j.error || `Redis HTTP ${r.status}`);
  return j.result;
}

async function load() {
  if (REDIS_URL) {
    try {
      const v = await redis(['GET', REDIS_KEY]);
      if (v) return JSON.parse(v);
    } catch (e) { console.error('Erro ao ler Redis:', e.message); }
    return DEFAULT_DATA;
  }
  try {
    return JSON.parse(fs.readFileSync(DATA_FILE, 'utf8'));
  } catch {
    return DEFAULT_DATA;
  }
}

async function save(data) {
  if (REDIS_URL) {
    await redis(['SET', REDIS_KEY, JSON.stringify(data)]);
    return;
  }
  if (process.env.VERCEL) {
    throw new Error('Armazenamento não configurado (conecte o Upstash Redis no projeto da Vercel).');
  }
  fs.writeFileSync(DATA_FILE, JSON.stringify(data, null, 2));
}

// Senha do painel: obrigatória na Vercel (qualquer pessoa na internet alcança a URL).
function checkAdmin(req, res, next) {
  const pwd = process.env.ADMIN_PASSWORD;
  if (!pwd) {
    if (process.env.VERCEL) return res.status(500).json({ error: 'Defina a variável ADMIN_PASSWORD na Vercel.' });
    return next(); // uso local sem senha
  }
  const sent = Buffer.from(String(req.get('x-admin-password') || ''));
  const want = Buffer.from(pwd);
  const ok = sent.length === want.length && require('crypto').timingSafeEqual(sent, want);
  if (!ok) return res.status(401).json({ error: 'Senha incorreta' });
  next();
}

function escapeHtml(s) {
  return String(s ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function render(template, fields) {
  return template.replace(/\{\{\s*(\w+)\s*\}\}/g, (_, key) => escapeHtml(fields[key]));
}

const app = express();
app.use(express.json({ limit: '1mb' }));
app.use(express.static(path.join(__dirname, 'public'), {
  etag: false,
  lastModified: false,
  setHeaders: res => res.set('Cache-Control', 'no-store')
}));

app.set('trust proxy', true);

// Descobre a URL pública do ngrok pela API local do agente (porta 4040).
async function detectNgrok() {
  if (process.env.VERCEL) return '';
  try {
    const r = await fetch('http://127.0.0.1:4040/api/tunnels');
    const t = (await r.json()).tunnels.find(x => x.public_url.startsWith('https://'));
    return t ? t.public_url : '';
  } catch { return ''; }
}

// Manifesto dinâmico, gerado a partir de manifest.template.xml.
// Ordem do domínio: PUBLIC_URL (se definida) > domínio pelo qual foi acessado >
// ngrok detectado (quando acessado por localhost).
app.get('/manifest.xml', async (req, res) => {
  const host = req.get('x-forwarded-host') || req.get('host');
  const isLocal = /^(localhost|127\.0\.0\.1|\[::1\])(:\d+)?$/.test(host);
  let base = (process.env.PUBLIC_URL || '').replace(/\/+$/, '') || `https://${host}`;
  if (isLocal && !process.env.PUBLIC_URL) {
    const n = await detectNgrok();
    if (n) base = n;
  }
  const xml = fs.readFileSync(path.join(__dirname, 'manifest.template.xml'), 'utf8')
    .split('https://localhost:3000').join(base);
  res.set('Cache-Control', 'no-store');
  res.set('X-Manifest-Base', base);
  if (req.query.baixar) res.set('Content-Disposition', 'attachment; filename="manifest.xml"');
  res.type('application/xml').send(xml);
});

app.get('/', (req, res) => res.redirect('/admin.html'));

app.options('/api/signature', (req, res) => {
  res.set({
    'Access-Control-Allow-Origin': '*',
    'Access-Control-Allow-Headers': 'ngrok-skip-browser-warning, content-type',
    'Access-Control-Allow-Methods': 'GET, OPTIONS'
  });
  res.sendStatus(204);
});

// Usado pelo suplemento: devolve a assinatura já pronta (HTML).
app.get('/api/signature', async (req, res) => {
  const d = await load();
  res.set('Cache-Control', 'no-store');
  res.set('Access-Control-Allow-Origin', '*');
  res.set('Access-Control-Allow-Headers', 'ngrok-skip-browser-warning, content-type');
  res.json({ html: render(d.template, d.fields), updatedAt: d.updatedAt });
});

// Usado pelo painel admin.
app.get('/api/config', async (req, res) => {
  res.set('Cache-Control', 'no-store');
  res.json(await load());
});


app.post('/api/config', checkAdmin, async (req, res) => {
  const { fields, template } = req.body || {};
  if (!fields || typeof fields !== 'object' || typeof template !== 'string') {
    return res.status(400).json({ error: 'Formato inválido' });
  }
  const data = { fields, template, updatedAt: new Date().toISOString() };
  try {
    await save(data);
  } catch (e) {
    return res.status(500).json({ error: e.message });
  }
  res.json({ ok: true, updatedAt: data.updatedAt });
});

function announceNgrok() {
  let shown = '';
  const tick = async () => {
    const url = await detectNgrok();
    if (url && url !== shown) {
      shown = url;
      console.log('\n=== ngrok detectado ===');
      console.log('Painel admin:        ' + url + '/admin.html');
      console.log('Manifesto (Outlook): ' + url + '/manifest.xml');
      console.log('DIAGNÓSTICO:         ' + url + '/diagnostico.html  <- baixe o manifesto por aqui\n');
    }
  };
  tick();
  setInterval(tick, 4000).unref();
}

async function start() {
  if (process.env.HTTP === '1' || process.argv.includes('--http')) {
    app.listen(PORT, () => {
      console.log(`Servidor HTTP em http://localhost:${PORT} (o ngrok cuida do HTTPS)`);
      announceNgrok();
    });
    return;
  }
  const devCerts = require('office-addin-dev-certs');
  const options = await devCerts.getHttpsServerOptions();
  https.createServer(options, app).listen(PORT, () => {
    console.log(`Painel admin:  https://localhost:${PORT}/admin.html`);
    console.log(`Manifesto:     https://localhost:${PORT}/manifest.xml`);
  });
}

module.exports = app; // a Vercel usa este app como função serverless (api/index.js)

if (require.main === module) {
  start().catch(err => {
    console.error('Erro ao iniciar:', err);
    process.exit(1);
  });
}
