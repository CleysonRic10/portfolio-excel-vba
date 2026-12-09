# Portfólio Excel VBA

Planilhas que resolvem rotinas de **compras, estoque, vendas e frete** com Excel e VBA.

> Projetos de estudo e portfólio. Empresas, clientes e notas de exemplo são **fictícios**, e os documentos gerados **não têm valor fiscal**.

## Projetos

| Projeto | O que faz | Destaques |
|---|---|---|
| [**Compras, Estoque e Vendas (v2)**](nf-estoque-venda-v2/) | Importa o XML da NF-e de compra, controla o estoque e faz orçamentos e vendas | Formulários, custo médio ponderado, histórico do cliente, PDF simulado da nota |
| [**Calculadora de Frete Fracionado**](calculadora-frete/) | Forma o preço de carga fracionada a partir do custo por km de cada veículo | Peso cubado e taxado, ocupação do veículo, PDF do orçamento |
| [**NF de Compra → Preço de Venda (v1)**](nf-compra-venda/) | Lê o XML da compra, calcula custo e preço de venda e gera o espelho da nota | *Markup divisor*; primeira versão da ideia que evoluiu para a v2 |

## Como testar

1. Baixe o repositório em **Code › Download ZIP**.
2. Abra a pasta do projeto e siga o **Como usar** do README dele.
3. Habilite as macros somente depois de conferir o código, que está em texto na pasta `vba/` de cada projeto.

## O que foi praticado

- Leitura de XML de NF-e em VBA puro, sem bibliotecas externas
- Formulários (UserForm) com controles criados por código, inclusive para o Excel no Mac
- Regras de negócio: custo médio, formação de preço, bloqueio de venda sem estoque e de nota repetida
- Geração de PDF a partir da planilha
- Versionamento com Git e GitHub

## Autor

**Cleyson Ricardo**: técnico em eletrotécnica, formado em Sistemas de Informação, com mais de 20 anos em operações portuárias.
[LinkedIn](https://www.linkedin.com/in/cleysonricardo) · [GitHub](https://github.com/CleysonRic10)
