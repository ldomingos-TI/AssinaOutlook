let signatureHtml = '';
let lastUpdated = undefined;

const $ = id => document.getElementById(id);
const setMsg = text => { $('msg').textContent = text; };

// Sempre busca a versão mais recente no servidor (sem cache).
async function fetchSignature() {
  const r = await fetch('/api/signature?t=' + Date.now(), { cache: 'no-store', headers: { 'ngrok-skip-browser-warning': '1' } });
  if (!r.ok) throw new Error('Não foi possível buscar a assinatura (HTTP ' + r.status + ')');
  return r.json();
}

function showVersion(updatedAt) {
  $('version').textContent = updatedAt
    ? 'Versão salva em ' + new Date(updatedAt).toLocaleString('pt-BR')
    : 'Versão padrão (nada foi salvo no painel ainda)';
}

async function loadSignature() {
  const d = await fetchSignature();
  if (d.updatedAt !== lastUpdated || !signatureHtml) {
    signatureHtml = d.html;
    lastUpdated = d.updatedAt;
    $('preview').innerHTML = d.html;
    showVersion(d.updatedAt);
  }
  $('btn').disabled = false;
}

function setSignature(html) {
  return new Promise((resolve, reject) => {
    const item = Office.context.mailbox.item;
    const opts = { coercionType: Office.CoercionType.Html };
    const done = res => res.status === Office.AsyncResultStatus.Succeeded
      ? resolve()
      : reject(new Error(res.error.message));
    // setSignatureAsync (Mailbox 1.10) troca a assinatura anterior;
    // se não existir, insere onde está o cursor.
    if (item.body.setSignatureAsync) {
      item.body.setSignatureAsync(html, opts, done);
    } else {
      item.body.setSelectedDataAsync(html, opts, done);
    }
  });
}

// Busca a versão mais nova NO MOMENTO do clique e insere.
async function insertSignature() {
  $('btn').disabled = true;
  try {
    await loadSignature();
    await setSignature(signatureHtml);
    setMsg('Assinatura inserida (' + new Date().toLocaleTimeString('pt-BR') + ').');
  } catch (e) {
    setMsg('Erro: ' + e.message);
  } finally {
    $('btn').disabled = false;
  }
}

Office.onReady(async () => {
  $('btn').addEventListener('click', insertSignature);
  $('refresh').addEventListener('click', () => loadSignature().then(() => setMsg('Atualizado.')).catch(e => setMsg(e.message)));

  // Preferência: inserir automaticamente quando o painel abrir.
  let auto = false;
  try { auto = localStorage.getItem('autoInsert') === '1'; } catch (e) {}
  $('auto').checked = auto;
  $('auto').addEventListener('change', () => {
    try { localStorage.setItem('autoInsert', $('auto').checked ? '1' : '0'); } catch (e) {}
  });

  try {
    await loadSignature();
    if (auto) await insertSignature();
  } catch (e) {
    $('preview').textContent = e.message;
  }

  // Mantém a prévia em dia enquanto o painel está aberto.
  setInterval(() => loadSignature().catch(() => {}), 5000);
  window.addEventListener('focus', () => loadSignature().catch(() => {}));

  // Painel fixado: recarrega ao trocar de e-mail.
  try {
    Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => {
      loadSignature().catch(() => {});
    });
  } catch (e) {}
});
