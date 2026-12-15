# Alertas diários por e-mail — configuração (faça uma vez)

## 1. Criar conta no Resend (gratuito)
1. Acesse resend.com e crie a conta.
2. Em **API Keys → Create API Key**, copie a chave (começa com `re_`).
3. Teste rápido, sem domínio: o Resend envia de `onboarding@resend.dev`, mas só entrega para o e-mail da sua conta.
4. Para enviar a todos: **Domains → Add Domain → controle5gsp.com.br**. O Resend mostra 3 ou 4 registros (SPF, DKIM, MX). Adicione-os no site onde o domínio foi comprado (ex.: Registro.br → DNS) e clique em **Verify**.

## 2. Variáveis na Vercel (Project → Settings → Environment Variables)
| Nome | Valor |
|---|---|
| RESEND_API_KEY | a chave `re_...` |
| EMAIL_FROM | `Alertas 5G <alertas@controle5gsp.com.br>` (sem domínio verificado, deixe sem esta variável) |
| CRON_SECRET | uma frase longa e aleatória (inventada por você) |
| APP_URL | `https://controle-5g-beta.vercel.app` (o link que sai no e-mail) |

Depois de salvar as variáveis, faça um novo deploy (Deployments → ⋯ → Redeploy).

## 3. Publicar os arquivos novos no GitHub
Suba o projeto completo (pastas `api`, `src` e o arquivo `vercel.json`).

## 4. Usar
1. Entre como master → painel **Alertas por e-mail → Abrir**.
2. Cole os e-mails (um por linha), marque "Envio automático ligado" e **Salvar**.
3. Digite seu e-mail e clique em **Enviar teste agora**.
4. O envio automático acontece em dias úteis por volta das 14h (horário de Brasília). Fins de semana e feriados nacionais ficam de fora; feriados municipais ou pontes você cadastra no painel.
