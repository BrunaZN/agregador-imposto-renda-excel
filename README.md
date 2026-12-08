# 📄 Declara Fácil: Agregador de Dados para Imposto de Renda no Excel

Projeto desenvolvido para o desafio da **DIO**. A proposta é uma ferramenta feita só com Excel que reúne, em um único arquivo, as informações que a gente precisa ter em mãos na hora de declarar o Imposto de Renda: dados pessoais, informes bancários e entradas mensais de dinheiro.

A ideia é que qualquer pessoa consiga preencher a planilha sem conhecer Excel a fundo. Para isso ela tem menu de navegação, listas suspensas, formatação automática dos campos e proteção contra edição acidental.

---

## 📁 Estrutura do repositório

```
agregador-imposto-renda-excel/
├── README.md                          # esta documentação
├── planilha/
│   └── agregador-imposto-renda.xlsx   # a ferramenta
└── images/                            # capturas de tela usadas no README
```

---

## 🗂️ Como a planilha está organizada

O arquivo tem **4 abas**. Três ficam visíveis para o usuário e uma fica oculta, servindo de base de dados.

| Aba | Visível | Para que serve |
|-----|:-------:|----------------|
| `TITULAR` | ✅ | Dados cadastrais da pessoa física |
| `INFORMES` | ✅ | Saldos dos bancos e o total consolidado |
| `NOTAS` | ✅ | Registro das entradas mês a mês (holerite, CNPJ, freelance) |
| `TABELAS` | ❌ oculta | Lista de 50 bancos usada nas validações |

### 1. Dados do titular (`TITULAR`)

Formulário com os campos pedidos na declaração:

- Nome, CPF, data de nascimento e título de eleitor
- Cônjuge
- Endereço (rua completa e abreviada) e CEP
- Telefone, celular e e-mail
- Três perguntas de **SIM / NÃO**: houve alterações desde a entrega anterior, cônjuge é dependente, é residente no exterior
- **Validação automática do CPF** ao lado do campo: mostra "✔ CPF válido" ou "✖ CPF inválido" (veja [Melhorias que implementei](#-melhorias-que-implementei))

![Aba TITULAR](images/01-titular.png)

### 2. Informes de rendimentos bancários (`INFORMES`)

Espaço para até **3 bancos**. Para cada um:

- **Banco**: escolhido de uma lista suspensa
- **Valor atual**: saldo em R$
- **Anexo**: nome do arquivo do informe (ex.: `informe_2025.pdf`)

No topo da aba aparece o **TOTAL**, calculado com:

```excel
=SOMA(D11;D16;D21)
```

![Aba INFORMES](images/02-informes.png)

### 3. Notas bancárias ou extrato de holerites (`NOTAS`)

Uma **Tabela do Excel** (`Tabela1`) com as colunas **DATA**, **CATEGORIA** e **VALOR**, para lançar cada entrada de receita do ano. Por ser uma tabela formatada, ela já vem com filtro, linhas zebradas e cresce sozinha quando você adiciona um registro novo.

Ao lado da tabela fica o **Resumo por categoria**, que soma sozinho quanto entrou de HOLERITE, CNPJ e FREELANCE e mostra o **total do ano**.

![Aba NOTAS](images/03-notas.png)

---

## ⚙️ Recursos do Excel utilizados

### Menu de navegação com hiperlinks
Na coluna A de cada aba há um menu lateral com a marca **DECLARA FÁCIL** e botões feitos com formas (retângulos de cantos arredondados). Cada botão tem um hiperlink interno:

| Botão | Destino |
|-------|---------|
| TITULAR | `#TITULAR!C1` |
| INFORMES | `#INFORMES!C1` |
| NOTAS | `#NOTAS!C1` |
| PRÓXIMO -> / <- ANTERIOR | avança ou volta uma aba no fluxo |

Também há um ícone `</>` com link externo para o meu perfil no GitHub.

> **Como fazer:** Inserir > Formas, desenhar o botão, clicar com o botão direito > *Link* > *Colocar neste documento* e escolher a aba e a célula.

### Validação de dados (listas suspensas)

| Onde | Tipo | Origem |
|------|------|--------|
| `TITULAR!D17:D19` | Lista | `SIM,NÃO` |
| `INFORMES!D10`, `D15`, `D20` | Lista | `=TABELAS!$A$2:$A$51` |
| `NOTAS!D9:D35` | Lista | `HOLERITE,CNPJ,FREELANCE` |

A validação dos bancos tem mensagens personalizadas:
- **Mensagem de entrada**: "Informe um banco vinculado ao seu cpf"
- **Alerta de erro**: título "Banco não encontrado", texto "Informe um banco da lista"

> **Como fazer:** Dados > Validação de Dados > Permitir: *Lista*. As abas *Mensagem de entrada* e *Alerta de erro* ficam na mesma janela.

### Formatação personalizada de números
Os números são guardados "limpos" e a máscara é aplicada só na exibição. Quem preenche digita apenas os números:

| Campo | Código de formato | Resultado |
|-------|-------------------|-----------|
| CPF | `000"."000"."000"-"00` | `123.123.123-87` |
| CEP | `00000\-000` | `98765-432` |
| Telefone | `"("00") "0000"-"0000` | `(11) 3171-3388` |
| Celular | `"("00") "00000"-"0000` | `(11) 93171-3388` |
| Valores | `"R$" #,##0.00` | `R$ 5.000,00` |
| Data (NOTAS) | `mmmm-yyyy` | `abril-2025` |

> **Como fazer:** Ctrl + 1 > Número > *Personalizado* e digitar o código.

### Hiperlink de e-mail
O campo de e-mail usa um link `mailto:` com assunto já preenchido, para abrir o cliente de e-mail com um clique:

```
mailto:email@exemplo.com?subject=Oi, precisamos falar sobre sua declaração
```

### Proteção de planilha
As abas visíveis estão protegidas com a opção **"Selecionar células bloqueadas" desmarcada**. Assim o usuário só consegue clicar e digitar nas células de entrada, que foram desbloqueadas antes. Rótulos, fórmulas e o layout ficam protegidos contra alterações acidentais.

> **Como fazer:** selecionar as células de entrada > Ctrl + 1 > Proteção > desmarcar *Bloqueadas*. Depois: Revisão > Proteger Planilha.

### Aba oculta como base de dados
A aba `TABELAS` guarda a lista de bancos (código + nome, ex.: `260 - Nubank`, `341 - Itaú Unibanco`). Ela fica oculta para não poluir a interface, mas continua alimentando a validação.

> **Como fazer:** botão direito na guia da aba > *Ocultar*.

### Interface limpa
Linhas de grade e cabeçalhos de linha/coluna foram desativados (Exibir > desmarcar *Linhas de Grade* e *Títulos*). Com isso a planilha parece mais um aplicativo do que uma grade de células.

---

## ▶️ Como usar

1. Baixe o arquivo [`planilha/agregador-imposto-renda.xlsx`](planilha/agregador-imposto-renda.xlsx) e abra no Excel.
2. Na aba **TITULAR**, preencha seus dados. Digite CPF, CEP e telefones só com números.
3. Clique em **PRÓXIMO ->** ou em **INFORMES** no menu e escolha seus bancos na lista.
4. Na aba **NOTAS**, lance cada entrada do ano com data, categoria e valor.
5. Na hora de declarar, todas as informações estarão reunidas em um só lugar.

> Os dados que vêm no arquivo são **fictícios** e servem só de exemplo.

---

## 💡 O que aprendi

- **Validação de dados** evita erro de digitação e padroniza as respostas. É o que torna os dados confiáveis depois.
- **Formatos personalizados** deixam a planilha amigável sem mudar o valor guardado na célula.
- **Formas com hiperlinks** são um jeito simples de criar navegação, sem precisar de VBA.
- **Proteção de planilha** combinada com células desbloqueadas guia o usuário pelos campos certos.
- Guardar listas de apoio em uma **aba oculta** separa os dados da interface e facilita a manutenção. Para incluir um banco novo, basta editar a aba `TABELAS`.

## ✨ Melhorias que implementei

Depois de concluir o projeto das aulas, personalizei a ferramenta e acrescentei duas funcionalidades por conta própria.

### Identidade visual própria
- Nome **Declara Fácil**, com logo próprio (um documento com um check) no lugar da marca do modelo.
- Paleta **verde-azulada**: troquei a cor de destaque do tema (`accent5`), que também colore a Tabela do Excel, e os tons dos títulos, botões e degradês do menu.
- Valores de exemplo realistas na aba INFORMES.

### Validação do CPF pelos dígitos verificadores (`TITULAR!E7`)
O CPF tem dois dígitos finais que são calculados a partir dos 9 primeiros. A fórmula refaz esse cálculo e compara com o que foi digitado:

```excel
=SE(D7="";"";SE(E(
   TEXTO(D7;"00000000000")<>REPT(ESQUERDA(TEXTO(D7;"00000000000");1);11);
   MOD(MOD(SOMARPRODUTO(--EXT.TEXTO(TEXTO(D7;"00000000000");{1;2;3;4;5;6;7;8;9};1);{10;9;8;7;6;5;4;3;2})*10;11);10)=--EXT.TEXTO(TEXTO(D7;"00000000000");10;1);
   MOD(MOD(SOMARPRODUTO(--EXT.TEXTO(TEXTO(D7;"00000000000");{1;2;3;4;5;6;7;8;9;10};1);{11;10;9;8;7;6;5;4;3;2})*10;11);10)=--EXT.TEXTO(TEXTO(D7;"00000000000");11;1));
   "✔ CPF válido";"✖ CPF inválido"))
```

Como funciona:
- `TEXTO(D7;"00000000000")` garante os 11 dígitos, inclusive zeros à esquerda.
- `SOMARPRODUTO` multiplica cada dígito pelo seu peso (10 a 2 para o 1º verificador, 11 a 2 para o 2º).
- `MOD(MOD(soma*10;11);10)` é a regra oficial do dígito verificador.
- A comparação com `REPT` recusa CPFs com todos os dígitos iguais (ex.: 111.111.111-11), que passariam na conta mas são inválidos.

Testei com CPFs válidos e inválidos, com dígitos repetidos e com números curtos.

### Resumo por categoria na aba NOTAS (`NOTAS!G7:H12`)
Um quadro que soma as entradas de cada categoria com `SOMASE` e mostra o total do ano:

```excel
=SOMASE($D$9:$D$35;G9;$E$9:$E$35)   ' total da categoria da linha
=SOMA(H9:H11)                       ' total do ano
```

## 🚀 Melhorias futuras

- Transformar a lista de bancos em uma Tabela, para a validação crescer sozinha
- Somar as entradas também por mês
- Trocar o campo de anexo por um hiperlink que abra o arquivo do informe
- Criar uma aba de resumo com gráficos

---

## 🛠️ Tecnologias

- Microsoft Excel
- Git e GitHub (documentação)

## 👤 Autora

**Bruna** · [GitHub @BrunaZN](https://github.com/BrunaZN)

Projeto feito no bootcamp da [DIO](https://www.dio.me/).
