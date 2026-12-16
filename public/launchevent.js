// Roda sozinho (sem painel) toda vez que o usuário abre um novo e-mail,
// resposta ou encaminhamento: busca a assinatura mais recente e aplica.
// Se o suplemento for servido por outra URL (ex.: ngrok), troque FALLBACK_BASE.
const FALLBACK_BASE = 'https://localhost:3000';

function baseUrl() {
  try {
    if (typeof location !== 'undefined' && /^https?:/.test(location.origin)) return location.origin;
  } catch (e) {}
  return FALLBACK_BASE;
}

async function fetchSignature() {
  const r = await fetch(baseUrl() + '/api/signature?t=' + Date.now(), { cache: 'no-store', headers: { 'ngrok-skip-browser-warning': '1' } });
  if (!r.ok) throw new Error('HTTP ' + r.status);
  return r.json();
}

async function onNewMessageComposeHandler(event) {
  console.log('[assinatura] OnNewMessageCompose disparou; origem:', baseUrl());
  try {
    const d = await fetchSignature();
    Office.context.mailbox.item.body.setSignatureAsync(
      d.html,
      { coercionType: Office.CoercionType.Html },
      res => { console.log('[assinatura] setSignatureAsync:', res.status, res.error ? res.error.message : ''); event.completed(); }
    );
  } catch (e) {
    // Sem servidor/rede: deixa o e-mail abrir normalmente, sem travar.
    console.log('[assinatura] erro ao buscar assinatura:', e && e.message);
    event.completed();
  }
}

Office.actions.associate('onNewMessageComposeHandler', onNewMessageComposeHandler);
