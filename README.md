# Organizador de Notas e Despesas — Minimercado

Protótipo em Python para padronização, categorização e auditoria básica de lançamentos fiscais/operacionais despadronizados, simulando a rotina de um minimercado autônomo.

## Problema
Em operações do varejo, dados de notas e despesas frequentemente chegam com formatos mistos de data, valores monetários em texto, campos ausentes (como CNPJ) e lançamentos duplicados, gerando retrabalho manual em planilhas.

## O que o script faz
1. **Padronização:** normaliza datas em formatos variados para `DD/MM/AAAA`, converte valores sujos (ex: `R$ 1.850,90` ou `199.90`) para formato numérico e limpa textos.
2. **Categorização:** classifica os gastos automaticamente por regras de negócio (Estoque, Energia/Conectividade, Meios de Pagamento, Manutenção, Tributos).
3. **Auditoria:** identifica notas fiscais duplicadas, registros sem CNPJ e itens não categorizados.
4. **Exportação:** gera um arquivo Excel (`relatorio_fiscal_organizado.xlsx`) com três abas: `Lancamentos_Limpos`, `Resumo_por_Categoria` e `Alertas_Auditoria`.

## Como executar
```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python organizador.py
