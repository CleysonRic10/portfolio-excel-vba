# NF de Compra → Preço de Venda → Espelho de NF de Venda (Excel VBA)

Automação em **Excel VBA** que lê o XML de uma **NF-e de compra**, calcula o **custo de aquisição** e o **preço de venda** de cada produto e gera o **espelho da nota fiscal de venda**.

> Projeto de estudo e portfólio. A nota de exemplo é **fictícia** e o espelho gerado **não tem valor fiscal**. A emissão oficial de NF-e exige um sistema autorizado pela SEFAZ e certificado digital.

## O que a planilha faz

1. **Importa a NF de compra:** lê o XML (layout NF-e 4.00) e preenche o fornecedor, o número da nota, os produtos, as quantidades, os valores, o frete, o IPI e o ICMS.
2. **Forma o preço de venda** pelo método do *markup divisor*:
   - **Custo total** = valor dos produtos + frete + IPI − crédito de ICMS (opcional)
   - **Preço de venda** = custo unitário ÷ (1 − (ICMS venda + PIS + COFINS + despesas + margem))
3. **Gera o espelho da NF de venda** com o cliente, os itens, os preços, o ICMS destacado e os totais, pronto para conferir ou imprimir.

Os percentuais ficam na aba **Config** e podem ser alterados. Os preços são recalculados na hora.

## Como usar

1. Abra um arquivo novo no Excel (Windows ou Mac) e salve como **Pasta de Trabalho Habilitada para Macro (.xlsm)**.
2. Abra o editor VBA (**Alt+F11** no Windows; **Ferramentas › Macro › Editor do Visual Basic** no Mac).
3. Use **Arquivo › Importar arquivo** e escolha `vba/NFCompraVenda.bas`.
4. Execute a macro **Configurar**. Ela cria as abas *Config*, *Compra* e *Venda*, com os botões.
5. Na aba **Compra**, clique em **1. Importar NF de compra (XML)** e escolha `exemplos/NF_compra_exemplo.xml`.
6. Clique em **2. Gerar espelho da NF de venda**.

## Resultado com a nota de exemplo

Percentuais padrão: ICMS 17%, PIS 1,65%, COFINS 7,6%, despesas 10% e margem 15%, num total de 51,25%. O ICMS da compra é creditado.

| Produto | Custo unit. (R$) | Preço de venda (R$) | Lucro unit. (R$) |
|---|---:|---:|---:|
| Cabo flexível 2,5 mm² – rolo 100 m | 160,77 | 329,79 | 49,47 |
| Disjuntor bipolar 32 A | 38,15 | 78,25 | 11,74 |
| Contator tripolar 25 A 220 V | 123,87 | 254,10 | 38,12 |
| Tomada industrial 3P+T 32 A | 51,85 | 106,37 | 15,96 |

## Detalhes técnicos

- **VBA puro e compatível com Windows e Mac:** não usa MSXML nem ADODB. A leitura do XML e a conversão de UTF-8 foram escritas no próprio módulo.
- Fórmulas com **nomes de intervalo** (`pMargem`, `pTotal`, `creditarICMS`…), fáceis de auditar na planilha.
- Arredondamento comercial e validação para que a soma dos percentuais fique abaixo de 100%.
- O código-fonte fica em `.bas` (texto), legível direto no GitHub.

## Estrutura

```
vba/NFCompraVenda.bas            código VBA
exemplos/NF_compra_exemplo.xml   NF-e fictícia para teste
```

## Autor

**Cleyson Ricardo**: técnico em eletrotécnica, formado em Sistemas de Informação, com mais de 20 anos em operações portuárias.
[LinkedIn](https://www.linkedin.com/in/cleysonricardo) · [GitHub](https://github.com/CleysonRic10)
