# Publicar na Vercel

1. Suba esta pasta para um repositório (GitHub) e importe na Vercel (New Project). Sem build command.
2. No projeto: Storage > Marketplace > Upstash for Redis > conectar ao projeto
   (cria as variáveis KV_REST_API_URL / KV_REST_API_TOKEN ou UPSTASH_REDIS_REST_*).
3. Settings > Environment Variables: crie ADMIN_PASSWORD com a senha do painel.
4. Faça um novo deploy (Redeploy) para as variáveis valerem.
5. Use SEMPRE o domínio de produção (ex.: https://seu-projeto.vercel.app), nunca o link de um
   deploy específico (ex.: seu-projeto-abc123-usuario.vercel.app): esses podem pedir login da Vercel.
6. Abra https://seu-projeto.vercel.app/diagnostico.html, baixe o manifest.xml por lá e instale no Outlook.
7. Painel: https://seu-projeto.vercel.app/admin.html (pede a senha ao salvar).

Uso local continua igual: npm install && npm run ngrok  (ou npm start com certificado do Office).
