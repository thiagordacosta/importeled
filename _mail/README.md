# Formulários de fornecedores

A página LED/comp.html continua usando FormSubmit enquanto data-mail-api estiver vazio. A página não faz um segundo envio automático se o Worker falhar.

## Ativação

1. Verifique avisos.importeled.club no Resend com os registros DNS de envio indicados pelo painel. Preserve os registros do Google Workspace do domínio principal. Crie uma chave de envio restrita ao subdomínio.
2. Com Node 22.19 ou superior, execute na pasta _mail os comandos abaixo. Digite a chave apenas no prompt de segredo do Wrangler. O Worker responde 503 sem a chave.

```sh
npx wrangler@4.177.0 login
npx wrangler@4.177.0 deploy --dry-run
npx wrangler@4.177.0 deploy
npx wrangler@4.177.0 secret put RESEND_API_KEY
```

3. Teste os formulários com a URL HTTPS fornecida pelo Wrangler seguida de /forms em data-mail-api. A origem autorizada é https://importeled.club. Para testar sem publicar, use uma cópia local da página carregada nessa origem com interceptação do HTML. Confira as mensagens de teste autorizadas e os eventos do Resend. Um ID indica aceitação pela API. A entrega no servidor de destino é um evento separado.
4. Após validar, publique a URL em data-mail-api com comp.js, comp.html e a política de privacidade. Para reverter, esvazie data-mail-api. O atributo action do cadastro serve ao fluxo sem JavaScript via FormSubmit.
5. Ao atualizar LED/data/comp-projects.js, republique também o Worker. O build gera o catálogo localmente a partir desse arquivo público. Nenhuma chave deve ficar no HTML, em arquivos públicos ou no Git.

Na raiz, rode `node --test tests/*.test.cjs`. Os testes de envio usam respostas simuladas.

## Arquivos da cotação

O formulário aceita um PDF, XLS ou XLSX de até 50 MiB. Até 10 MiB o arquivo segue diretamente com o e-mail via Resend. Para arquivos maiores, /forms/upload recebe uma linha JSON com os dados da proposta e os bytes do arquivo. O Worker grava partes de até 20 MiB no Workers KV e envia um link aleatório. O link permite acesso sem login a quem o possuir. As partes e os metadados expiram em sete dias. As cópias já baixadas e as mensagens de e-mail têm retenção independente. A validação por formato não substitui uma análise antivírus.

Na primeira publicação com arquivos grandes, use uma sessão com permissão para criar ou associar um namespace KV à variável QUOTE_FILES do Worker. Preserve a associação nas próximas publicações. Verifique as cotas de armazenamento e CPU da conta. Publique o Worker antes da página e confira o envio e a recuperação com um arquivo de teste autorizado. Se o armazenamento falhar, a proposta com arquivo grande não será enviada sem o anexo.
