# Preparador de Relatórios (Excel VBA)

> **EN:** Excel VBA workbook that standardizes, in one click, the daily reports of a collection operation (mailing, mass campaigns, call attempts and agents) from a single menu.

![Aba Menu montada pela macro `CriarMenu` (ilustração da tela).](docs/menu.png)
<sub>Aba Menu montada pela macro `CriarMenu` (ilustração da tela).</sub>

![Aba Mailing como vem exportada do sistema: cabeçalho deslocado, contrato faltando e chave incompleta — o que a macro corrige.](docs/mailing-bruto.png)
<sub>Aba Mailing como vem exportada do sistema: cabeçalho deslocado, contrato faltando e chave incompleta — o que a macro corrige.</sub>


Pasta de trabalho com macros que padroniza, com um clique, os relatórios diários de uma operação de cobrança. Ela deixa mailing, massivas, tentativas de ligação e operadores prontos para postar no discador e nas campanhas, a partir de um menu único.

> Versão anonimizada para portfólio. Nomes de pessoas, cliente, sistema e logos foram retirados; os dados do exemplo são fictícios.

## O problema

Cada relatório exportado chega com problemas:
- cabeçalho deslocado;
- datas e horários fora do padrão;
- IDs de operador faltando;
- linhas incompletas.

Antes, a correção era manual, relatório por relatório, todo dia. Com a ferramenta:

1. Cole cada relatório na aba de mesmo nome.
2. Clique no botão correspondente.

O resultado sai pronto para postar.

## Rotinas

| Botão | Macro | O que faz |
|---|---|---|
| Preparar Mailing | `RelatorioMailing` | Remove a linha em branco do topo e descarta registros incompletos: contrato vazio ou chave com menos de 24 caracteres. |
| Preparar Massivas | `RelatorioMassivas` | Põe a data da ação em `yyyymmdd` e preenche a hora da ação em sequência a partir das 08:00:00, um segundo por linha. |
| Preparar Tentlig | `RelatorioTentLigOp` | Pipeline em seis etapas (descrito abaixo). |
| Preparar Operadores | `RelatoriodeOperadores` | Resolve os IDs de operador e supervisor pela lista mestre e converte os tempos (detalhes abaixo). |
| Limpar Relatórios | `LimparConteudoPlanilhas` | Zera as abas de trabalho para o dia seguinte, com confirmação. |

O pipeline do **Preparar Tentlig**:

1. Trata as tentativas do discador: cabeçalho e hora sequencial.
2. Trata as tentativas dos operadores: cabeçalho, hora sequencial e remoção das linhas sem operador.
3. Copia as linhas dos operadores para baixo das do discador.
4. Copia a base inteira para a aba **TentLig**.
5. Limpa as abas intermediárias.
6. Converte a hora e remove as chaves repetidas.

O **Preparar Operadores** faz o seguinte:
- **Cruzamento por nome normalizado:** compara os nomes sem acento, sem diferença de maiúsculas e sem espaço duplicado, contra a aba **Lista Operadores**.
- **Quem falta cadastrar:** vai para o fim da lista, marcado em vermelho.
- **Linhas removidas:** IDs inválidos e operadores listados na aba **Configuração**.
- **Conversão de tempos:** os 14 tempos em segundos viram `hh:mm:ss`, e as horas de login e logout também.
- **Jornada:** padronizada em 8,8.

## Como montar a pasta de trabalho

1. Abra `exemplos/Preparador_Relatorios_exemplo.xlsx` no Excel. Ela já tem todas as abas e relatórios fictícios. Se quiser gerá-la de novo: `python exemplos/gerar_planilha_exemplo.py`.
2. Abra o editor do VBA (`Alt+F11`) e use **Arquivo › Importar arquivo** para trazer os três `.bas` de `vba/`.
3. Rode a macro `CriarMenu` (`Alt+F8`). Ela desenha os botões na aba **Menu**.
4. Salve como **Pasta de Trabalho Habilitada para Macro (.xlsm)**.

A aba **Como usar** da planilha de exemplo diz o que cada rotina deve produzir com aqueles dados (por exemplo, Mailing passa de 12 para 8 linhas e Operadores de 7 para 4), para conferir se a importação deu certo.

## Abas

| Aba | Papel |
|---|---|
| Menu | Botões das rotinas, montados pelo `CriarMenu` |
| Mailing, Massivas | Relatório colado e tratado no lugar |
| TentLig Discador, TentLig Operadores | Entradas do pipeline de tentativas; são limpas ao final |
| TentLig | Saída consolidada das tentativas |
| Operadores | Relatório de operadores, tratado no lugar |
| Lista Operadores | Lista mestre: nome, ID do operador, ID do supervisor |
| Configuração | Coluna A: operadores que não devem constar no relatório de operadores |
| Como usar | Instruções e resultado esperado com os dados de exemplo |

## Arquivos

```
vba/modRelatorios.bas     Mailing, Massivas, TentLig e Limpar
vba/modOperadores.bas     Operadores, normalização de nomes e lista de remoção
vba/modMenu.bas           CriarMenu: monta os botões da aba Menu
exemplos/                 planilha de exemplo e o script que a gera
```

## Codificação dos `.bas`

O editor do VBA importa `.bas` em ANSI (Windows-1252). Se o arquivo estiver em UTF-8, os acentos das mensagens chegam estragados. O `.gitattributes` cuida disso: o repositório guarda os módulos em UTF-8, para o GitHub exibir direito, e o `git clone` os grava em Windows-1252, prontos para importar. Se você baixar o ZIP pelo GitHub, os arquivos vêm em UTF-8. Nesse caso, converta para Windows-1252 antes de importar, ou copie e cole o código direto no editor.
