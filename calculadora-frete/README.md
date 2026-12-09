# Calculadora de Frete Fracionado (Excel + VBA)

Planilha para formar o preço de **carga fracionada** (vários clientes no mesmo veículo) a partir do
custo real por km de cada veículo, cobrando pelo **peso taxado**: o maior entre o peso real e o peso cubado.

## Como usar

1. Abra `Calculadora-Frete-v6.xlsm` e habilite as macros.
2. Ajuste **Custos**, **Rotas** e **Config** com os seus dados.
3. Na aba **MENU**, clique no botão do orçamento para abrir o formulário.
4. Preencha cliente, transporte e mercadoria. Os valores são recalculados a cada alteração.
5. Salve o orçamento no histórico ou gere o PDF para o cliente.

## O orçamento

1. **Cliente**: nome, CNPJ, telefone/WhatsApp
2. **Transporte**: rota, distância (automática), volta vazia e veículo
3. **Mercadoria**: descrição, valor da NF e volumes (quantidade, medidas e peso), com peso real,
   cubado e taxado, ocupação do veículo e aviso se a carga **cabe ou não**
4. **Valor do frete**: frete-peso, seguro, GRIS, pedágio proporcional e total

Cada orçamento tem número, data, validade e situação.

## Abas

| Aba | O que faz |
|---|---|
| **MENU** | Tela inicial, com o botão que abre o formulário |
| **Orcamento** | Base do formulário e do PDF |
| **Fracionada** | Motor de cálculo: puxa os dados de Orcamento, Custos, Rotas e Config |
| **Custos** | Diesel, impostos, margem, seguro, GRIS, cubagem e custo por km de cada veículo |
| **Rotas** | Origem, destino, distância e pedágio por eixo na ida e na volta |
| **Config** | Padrões do orçamento: rota, veículo, validade, frete mínimo, diárias e ocupação |
| **Historico** | Criada automaticamente na primeira vez que um orçamento é salvo |

Na aba Custos: amarelo com texto azul = você preenche · verde = puxado de outra aba · preto = cálculo.

## Custo por km (aba Custos)

Exemplo: **Hyundai HR 0 km** com baú, R$ 195.000, diesel a R$ 6,99, 8,5 km/l, 4.000 km/mês:

| Custos variáveis | R$/km |
|---|---|
| Diesel (6,99 ÷ 8,5) | 0,82 |
| Óleo e filtros (R$ 950 a cada 10.000 km) | 0,10 |
| Pneus e alinhamento (R$ 3.000 ÷ 45.000 km) | 0,07 |
| Manutenção geral (reserva) | 0,22 |
| **Subtotal variável** | **1,20** |

| Custos fixos | R$/mês | R$/km |
|---|---|---|
| Depreciação (10% a.a.) | 1.625 | 0,41 |
| IPVA + licenciamento | 350 | 0,09 |
| Seguro + rastreador | 800 | 0,20 |
| Salário / pró-labore | 3.500 | 0,87 |
| **Subtotal fixo** | **6.275** | **1,57** |

**Custo total mínimo: R$ 2,77/km.**

Veículos cadastrados (0 km):

| Veículo | Capacidade líquida | Baú | Custo mínimo (4.000 km/mês) |
|---|---|---|---|
| Hyundai HR | 1.400 kg | 9 m³ | R$ 2,77/km |
| Iveco Daily 55-180 | 2.355 kg | 20 m³ | R$ 3,44/km |
| VW Delivery 9.180 | 5.075 kg | 32 m³ | R$ 3,97/km |
| MB Accelo 1017 | 5.190 kg | 30 m³ | R$ 4,08/km |

Valor dos 0 km pela Tabela FIPE do chassi, sem o baú. Carga útil + carroceria, PBT e pneus vêm das fichas
técnicas (fonte de cada um na linha 24 da aba Custos). Consumo, peso e volume do baú, preço dos pneus,
revisão, seguro e IPVA são **estimativas**: troque pelos seus valores.

## Fórmulas da Fracionada

```
Volume        = comprimento × largura × altura × quantidade
Peso cubado   = volume total × fator de cubagem (padrão 300 kg/m³)
Peso taxado   = o MAIOR entre o peso real total e o peso cubado total

Custo da viagem = diesel (ida carregado + volta vazio) + óleo/pneus/manutenção por km
                + custo fixo por km × km rodados + pedágio da volta vazia + diárias
Kg vendáveis  = maior entre (capacidade em kg) e (volume do baú × fator) × ocupação média
Custo por kg  = custo da viagem ÷ kg vendáveis
Frete-peso    = peso taxado × custo por kg ÷ (1 − impostos − margem)
Preço         = maior entre (frete-peso + ad valorem + GRIS) e o frete mínimo
Total         = preço + pedágio proporcional da ida
```

**Exemplo que vem preenchido na planilha:** 100 caixas de roupas, 1 palete de cerâmica e 8 colchões
somam 1.860 kg reais e 19,58 m³ (5.875,2 kg cubados). Num Iveco Daily 55-180, de Vila Velha a Linhares
(150 km), com volta vazia, 80% de ocupação e NF de R$ 20.000:

| Item | Valor |
|---|---:|
| Valor do frete (com seguro e GRIS) | R$ 2.130,94 |
| Pedágio proporcional | R$ 19,58 |
| **Total do orçamento** | **R$ 2.150,53** |

> Cliente, CNPJ e telefone do exemplo são fictícios. Os pedágios da aba Rotas também são fictícios e as
> distâncias são aproximadas. Confira os valores reais e o piso mínimo da ANTT quando se aplicar.

## Histórico de orçamentos

Ao salvar, cliente, rota, veículo e situação, junto com pesos e valores, viram uma linha na aba
**Historico**. Salvar de novo o mesmo número pergunta se deve substituir.

## Macros

| Macro | O que faz |
|---|---|
| `AbrirOrcamento` | Abre o formulário de orçamento |
| `SalvarOrcamento` | Grava o orçamento no Historico |
| `NovoFrete` | Limpa a tela e passa para o próximo número |
| `GerarPDF` | Salva o orçamento em PDF na pasta da planilha |
| `AdicionarRota` | Cadastra uma rota nova fazendo perguntas |
| `CriarBotoes` | Cria a aba MENU e os botões |
| `CriarConfig` | Cria a aba Config com os valores padrão |

Funções para usar nas células: `CUSTO_DIESEL`, `PRECO_FRETE` e `PESO_CUBADO`.

## Estrutura do repositório

```
Calculadora-Frete-v6.xlsm   planilha com o VBA e o formulário
vba/modFrete.bas            módulo principal em texto
vba/clsCampo.cls            classe que liga os eventos dos campos do formulário
```

O formulário `frmCliente` é um UserForm vazio: os campos são criados pelo código quando ele abre.
O Git não mostra diferenças dentro do `.xlsm`, então **exporte o módulo e a classe de novo** sempre que
mudar o código no Excel.

## Autor

**Cleyson Ricardo**: técnico em eletrotécnica, formado em Sistemas de Informação, com mais de 20 anos em operações portuárias.
[LinkedIn](https://www.linkedin.com/in/cleysonricardo) · [GitHub](https://github.com/CleysonRic10)
