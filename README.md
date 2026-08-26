# Automação de Relatório de Vendas

Solução em Python que transforma múltiplos arquivos Excel de vendas em um relatório profissional automaticamente.

## O Problema

# Automação de Relatório de Vendas

Solução em Python que transforma múltiplos arquivos Excel de vendas em um relatório profissional automaticamente.

## O Problema

Consolidar vários arquivos de vendas manualmente é demorado, repetitivo e sujeito a erros. Abrir vários Excels, copiar dados, calcular totais e formatar relatórios consome tempo valioso da equipe.

## A Solução

O usuário apenas:
1. Coloca os arquivos Excel na pasta `DADOS`
2. Executa o programa (`.exe` ou script Python)
3. Recebe automaticamente o arquivo `relatorio_vendas.xlsx` pronto

### O que o relatório entrega

| Aba | Conteúdo |
|-----|----------|
| **Resumo Vendedores** | Ranking com Total Vendido, Qtd. de Vendas e Ticket Médio |
| **Resumo Produtos** | Performance por produto (receita + quantidade) |
| **Dados Completos** | Base consolidada com rastreabilidade (Arquivo_Origem) |

## Tecnologias

- **Python 3**
- **Pandas** → leitura, limpeza e análise dos dados
- **OpenPyXL** → criação e formatação profissional do Excel
- Empacotado em **.exe** (funciona sem instalar Python)

## Como usar

### Opção 1 – Arquivo .exe (mais fácil)
1. Coloque os arquivos `.xlsx` dentro da pasta `DADOS`
2. Execute `automacao_relatorio.exe`
3. O relatório será gerado automaticamente

### Opção 2 – Via Python
```bash
# 1. Instale as dependências
pip install -r requirements.txt

# 2. Coloque os arquivos Excel na pasta DADOS

# 3. Execute
python src/automacao_relatorio.py
