# Painel Agroneto

Painel de faturamento diário (faturado, a faturar, projeção e resultado por consultor).

- `index.html` é a página. Ela pede uma senha e decifra `dados.json` no próprio celular.
- `dados.json` traz os números criptografados (AES-GCM). Sem a senha, o arquivo não pode ser lido.
- `build.py` gera o `dados.json` a partir da planilha de metas:
  `PAINEL_SENHA=... python3 build.py "META NOVEMBRO.xlsx"`

Uma tarefa agendada do Claude roda o `build.py` todo dia às 6h31 e publica o resultado aqui.
