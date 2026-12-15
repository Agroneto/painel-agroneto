# Painel Agroneto

Painel de faturamento diário (faturado, a faturar, projeção e resultado por consultor).

- `index.html` é a página. Ela pede uma senha e decifra `dados.json` no próprio celular.
- `dados.json` traz os números criptografados (AES-GCM). Sem a senha, o arquivo não pode ser lido.
- `build.py` gera o `dados.json` a partir da planilha de metas:
  `PAINEL_SENHA=... python3 build.py "META NOVEMBRO.xlsx"`

Uma tarefa agendada do Claude roda o `build.py` todo dia às 6h31 e publica o resultado aqui.

## Recuperação de clientes

- `clientes/index.html` é a página, com a mesma proteção por senha.
- `build_clientes.py` gera o `clientes/dados.json` criptografado a partir dos CSVs do Power BI:
  `PAINEL_SENHA=... python3 build_clientes.py compras_bi.csv carteira_bi.csv visitas_bi.csv`
