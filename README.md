# Painel TEDs do IFAP

Painel público dos Termos de Execução Descentralizada (TED) em que o IFAP
(UG 158150) recebe recursos e dos contratos do IFAP com fundações de apoio:
a FUNCERN (CNPJ 02.852.277/0001-78) e as demais encontradas automaticamente
no Contratos.gov.br (`data/outras-fundacoes.json`).

Os dados vêm somente de APIs de dados abertos:

- módulo TED do Transferegov: `api-publica.transferegov.gestao.gov.br/ted`
- Contratos.gov.br: `contratos.comprasnet.gov.br/api`

## Como funciona

- `index.html` é a página do painel. Ela lê `data/planos.json`,
  `data/funcern.json` e `data/meta.json`.
- `.github/workflows/atualizar.yml` roda uma vez por mês, no dia 2, às 07:30 (Brasília):
  executa `scripts/atualizar_site.py`, grava os dados novos no repositório,
  gera `downloads/ted-ifap.pdf` e `downloads/ted-ifap.xlsx` e publica o site
  no GitHub Pages.
- Se a API TED falhar ou devolver muito menos planos que a versão publicada,
  nada é gravado e o painel continua com os dados anteriores. Se só a API de
  contratos falhar, os contratos anteriores são mantidos e o painel mostra um
  aviso.

## Atualizar manualmente

Na aba **Actions** do repositório, abra **Atualizar painel** e clique em
**Run workflow**. No computador:

```
pip install -r requirements.txt
python scripts/atualizar_site.py
```

## Ressalvas

- O valor "Pago (aprox.)" soma os pagamentos registrados nos empenhos de cada
  contrato e deve ser conferido no Portal da Transparência.
- O vínculo entre contrato e plano TED é automático (mesmo valor e objeto
  semelhante) e deve ser confirmado no processo.
