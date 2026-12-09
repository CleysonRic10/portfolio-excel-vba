# Controle de Compras, Estoque e Vendas com NF-e (Excel VBA) – v2

Automação em **Excel VBA** que transforma o XML de uma **NF-e de compra** em **estoque** e controla as **vendas** a partir desse estoque.

> Projeto de estudo e portfólio. As notas de exemplo são **fictícias** e o PDF da nota de venda e a chave de acesso são **simulações sem valor fiscal**. A emissão oficial de NF-e exige um sistema autorizado pela SEFAZ e certificado digital.

## Abas da planilha

| Aba | O que faz |
|---|---|
| **Config** | Percentuais (ICMS, PIS, COFINS, despesas, margem), crédito de ICMS, dados do emitente e próximo orçamento |
| **MENU** | Botão que importa o XML, abre um **formulário de conferência** e, ao confirmar, **dá entrada no estoque**. O botão **VENDA** abre o formulário de orçamento e venda |
| **CLIENTE** | Cadastro de clientes (10 fictícios): nome, CNPJ/CPF, telefone e cidade/UF |
| **Estoque** | Saldo de cada produto, **custo médio ponderado**, preço de venda e valor total em estoque |
| **Movimentos** | Histórico automático de compras, orçamentos e vendas, com o saldo após cada movimento, os dados das notas de compra e a chave simulada das vendas |

## Regras de negócio

- **Custo de entrada** = valor dos produtos + frete + IPI − crédito de ICMS (opcional).
- **Custo médio ponderado**: a cada nova compra, o custo é recalculado com base no saldo anterior.
- **Preço de venda** (*markup divisor*) = custo médio ÷ (1 − (ICMS + PIS + COFINS + despesas + margem)).
- Uma **mesma NF não pode ser lançada duas vezes**, porque o sistema confere a chave de acesso.
- A venda só é confirmada se **todos os itens tiverem estoque**. O mesmo produto repetido é somado antes da conferência.
- Na **consulta** (no formulário, digite o número da NF e tecle TAB) o botão Confirmar fica escondido, então nada é lançado de novo.
- Ao importar o XML de uma nota **já lançada**, o formulário abre sem o botão Confirmar e informa a data da entrada.
- No formulário de **venda**, o número do próximo orçamento já vem preenchido (para consultar um anterior, digite o número e tecle TAB). O cliente é buscado pelo CNPJ/CPF (TAB, ou ⌘V / Ctrl+V para colar e buscar). O **orçamento** fica em Movimentos como *Orçado* (documento *ORC n*), sem baixar o estoque; só ao **confirmar** vira *Venda*, com numeração própria no formato *NF 0001/26* (o orçamento de origem fica na coluna *Orçamento*). As entradas de estoque ficam como *Compra*, já com o preço de venda.
- Depois do CNPJ/CPF, as opções **Novo**, **Orçamento** e **Compra** mostram o histórico do cliente; basta escolher o documento na lista.
- Ao confirmar a venda, é gravada uma **chave de acesso simulada** (44 dígitos, com dígito verificador) e gerado o **PDF da nota** na pasta `notas/`, que **abre na tela**, marcado como *SIMULAÇÃO – SEM VALOR FISCAL*. Ao consultar uma venda, o botão **Gerar PDF da nota** reimprime.

## Como usar

1. Crie uma pasta de trabalho nova e salve como **.xlsm** (habilitada para macro).
2. No editor VBA, use **Arquivo › Importar arquivo** e escolha `vba/frmCompra.frm` (o `.frx` precisa estar na mesma pasta).
3. Importe também `vba/frmVenda.frm` e `vba/EstoqueVendas.bas`.
4. Execute a macro **Configurar**.
5. Na aba **MENU**, importe `exemplos/NF_compra_exemplo.xml`, confira o formulário e clique em **Confirmar**. Repita com `exemplos/NF_compra_exemplo_2.xml`.

Os dados da empresa (emitente da venda) vêm do destinatário da NF de compra. Os clientes ficam na aba **CLIENTE**.

6. No botão **VENDA**, digite o CNPJ/CPF, adicione itens, salve o orçamento e confirme. No Mac, o Excel pode pedir permissão para gravar o PDF.

## Resultado com as duas notas de exemplo

Percentuais padrão: 51,25% no total, com o ICMS da compra creditado.

| Produto | Qtd em estoque | Custo médio (R$) | Preço de venda (R$) |
|---|---:|---:|---:|
| Cabo flexível 2,5 mm² – rolo 100 m | 30 | 162,35 | 333,03 |
| Disjuntor bipolar 32 A | 60 | 37,73 | 77,40 |
| Contator tripolar 25 A | 15 | 123,87 | 254,10 |
| Tomada industrial 3P+T 32 A | 25 | 51,85 | 106,37 |
| Interruptor DR bipolar 40 A | 10 | 107,62 | 220,77 |
| Refletor LED 50 W | 30 | 45,55 | 93,44 |

## Detalhes técnicos

- **VBA puro e compatível com Windows e Mac:** não usa MSXML, ADODB nem `Scripting.Dictionary`.
- A leitura do XML e a conversão de UTF-8 foram escritas no próprio módulo.
- Fórmulas com **nomes de intervalo** (`pTotal`, `pMargem`, `emitNome`…), fáceis de auditar.
- Os formulários criam os controles em tempo de execução, o que permite montá-los também no Excel para Mac.

## Autor

**Cleyson Ricardo**: técnico em eletrotécnica, formado em Sistemas de Informação, com mais de 20 anos em operações portuárias.
[LinkedIn](https://www.linkedin.com/in/cleysonricardo) · [GitHub](https://github.com/CleysonRic10)
