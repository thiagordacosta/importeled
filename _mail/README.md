# Formulários de fornecedores

A página LED/comp.html continua usando FormSubmit enquanto data-mail-api estiver vazio. A página não faz um segundo envio automático se o Worker falhar.

## Ativação

1. Crie o Worker com este diretório (`wrangler deploy` a partir de `_mail/`).
2. Defina o secret `RESEND_API_KEY` (Resend) e o secret `NOTIFY_SECRET` (token para disparo manual).
3. Confirme o binding KV `QUOTE_FILES` e o rate limit `SUBMISSIONS`.
4. Em `LED/comp.html`, preencha `data-mail-api` com a URL `https://<worker>/forms`.
5. O cron `*/10 * * * *` consulta a planilha pública de leads e avisa os fornecedores cadastrados.

O Worker só aceita `Origin: https://importeled.club` nos formulários. O endpoint `/notify` usa `Authorization: Bearer <NOTIFY_SECRET>` e não depende de Origin.

## Cadastro (subscribe)

- O fornecedor envia só o e-mail.
- O Worker grava o endereço no KV (`sub:<email>`) e avisa `thiago@importeled.club`.
- O fornecedor recebe um e-mail de confirmação da assinatura.
- Não há lista pública de assinantes.

## Notificação automática de lead novo

Quando entra uma linha nova na planilha pública (mesmas colunas N–S do mural):

1. O cron (a cada 10 min) ou `POST /notify` compara os IDs `LED-####` com o estado em KV.
2. Na primeira execução, só registra o estado atual (não dispara e-mail em massa do histórico).
3. Projetos novos geram um e-mail por assinante, só com dados técnicos anônimos + link do mural.
4. Dados de contato do lead nunca entram no e-mail.

Disparo manual (após publicar projetos ou para teste):

```bash
curl -X POST "https://<worker>/notify" \
  -H "Authorization: Bearer $NOTIFY_SECRET" \
  -H "Content-Type: application/json" \
  -d '{}'
```

Opcional: envie `{"projects":[{"id":"LED-0076",...}]}` para notificar um conjunto já filtrado sem ler a planilha.

## Cotação (quote)

- O corpo só pode citar um `project` que exista no snapshot anônimo gerado de `LED/data/comp-projects.js`.
- O Worker monta o e-mail com id, medidas, ambiente, instalação e pitches. Qualquer campo extra do cliente é ignorado.
- O destino da cotação é fixo no código (`thiago@caring.com.br`).
- Anexos pequenos vão em base64 no JSON; arquivos grandes usam `POST /forms/upload` (JSON + binário) e ficam no KV por 7 dias, com link em `/download/:token`.

## Limites

- Rate limit por IP (`SUBMISSIONS`).
- JSON de cotação com teto baixo; upload grande no endpoint dedicado.
- Cotação com arquivo grande não será enviada sem o anexo.
