# Consulta da última resposta

A página `LED/calc.html` consulta diretamente as colunas N, Q, R e S da aba `Página1` da planilha DDW LEADs, seleciona a última linha retornada e calcula a estimativa. Não requer Apps Script. O ID da planilha está em `LED/calc-config.js`.

A planilha já estava acessível sem login no momento da configuração. A consulta solicita apenas dados técnicos, mas isso não restringe o acesso à planilha original: suas configurações de compartilhamento determinam quais outros dados também estão públicos.

A página não verifica a identidade do visitante: todos veem a mesma última resposta, que pode pertencer a outra pessoa. A atualização depende de quando a nova linha aparece na planilha e da atualização da resposta do Google. O cálculo usa a cotação de R$ 6,00, fator 2 e não inclui instalação.
