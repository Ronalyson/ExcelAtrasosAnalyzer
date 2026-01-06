# ExcelAtrasosAnalyzer

Script desenvolvido para automatizar a análise de planilhas de **boletos (contas a receber)**, separando valores pagos **com atraso** e **sem atraso** a partir do campo de juros.

Foi criado para evitar cálculos manuais em planilhas grandes, muitas vezes com mais de mil linhas, onde a análise manual se torna demorada e sujeita a erros.

## Contexto

Este script foi desenvolvido **sob demanda**, de acordo com o **modelo específico de planilha utilizado pela empresa que solicitou a solução**.

Na planilha:
- Valores **com juros** indicam boletos pagos com atraso
- Valores **sem juros** indicam boletos pagos em dia

As regras aplicadas refletem exatamente esse cenário real.

## O Que O Script Faz

- Soma valores pagos **sem atraso** (juros igual a zero)
- Soma valores pagos **com atraso** (juros maior que zero)
- Ignora células em **negrito**, evitando duplicidade de dados já consolidados
- Processa diretamente o arquivo Excel, sem necessidade de macros ou VBA

## Regras Utilizadas

- Coluna **E**: Valor do boleto
- Coluna **L**: Juros
- Células em negrito são desconsideradas
- Intervalo padrão: linhas 19 até 1913

Essas regras seguem o **layout específico da planilha da empresa** para a qual o script foi desenvolvido.

## Como Usar

### Executável (recomendado)
1. Execute o arquivo `.exe`
2. Selecione a planilha `.xlsm`
3. Escolha a aba
4. O resultado será exibido na tela

> Observação: é necessário ter o **Microsoft Excel instalado** no computador.

### Rodar via Python
```bash
pip install pywin32
python analyzer.py
