"""
Gera exemplos/Preparador_Relatorios_exemplo.xlsx: a pasta de trabalho com as
abas que as macros esperam, preenchidas com relatórios fictícios "como
exportados" (cabeçalho deslocado, IDs faltando, linhas incompletas).

    python gerar_planilha_exemplo.py

Depois: abrir no Excel, importar os .bas de vba/, rodar CriarMenu e salvar
como .xlsm. O que cada rotina deve fazer com estes dados está na aba
"Como usar".
"""

import os
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font

AQUI = os.path.dirname(os.path.abspath(__file__))
SAIDA = os.path.join(AQUI, "Preparador_Relatorios_exemplo.xlsx")
DIA = datetime(2026, 12, 17)

CABECALHO = Font(bold=True)
COOPS = ["COOPERATIVA ALFA", "COOPERATIVA BETA", "COOPERATIVA GAMA"]


def aba(wb, nome, cor, cabecalho=None, linhas=(), linha_em_branco=False):
    ws = wb.create_sheet(nome)
    ws.sheet_properties.tabColor = cor
    if linha_em_branco:
        ws.append([])                       # cabeçalho deslocado, como vem do sistema
    if cabecalho:
        ws.append(cabecalho)
        for c in ws[ws.max_row]:
            c.font = CABECALHO
    for linha in linhas:
        ws.append(list(linha))
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = 16
    return ws


def chave(i, curta=False):
    return f"0001{i:07d}" if curta else f"0001{i:07d}{i:013d}"   # 24 caracteres


def mailing():
    linhas = []
    for i in range(1, 13):
        contrato = "" if i in (4, 9) else f"{100000 + i}"
        linhas.append([COOPS[i % 3], chave(i, curta=i in (6, 11)), contrato,
                       f"000.000.{i:03d}-00", f"CLIENTE EXEMPLO {i:05d}", f"(00) 90000-{i:04d}", "31-60"])
    return ["COOPERATIVA", "CHAVE", "CONTRATO", "CPF_CNPJ", "NOME", "TELEFONE", "FAIXA_ATRASO"], linhas


def massivas():
    linhas = [[f"000.000.{i:03d}-00", f"{100000 + i}", COOPS[i % 3], "WHATSAPP", "CAMPANHA EXEMPLO",
               "ENVIADO", DIA, None] for i in range(1, 11)]
    return ["CPF_CNPJ", "CONTRATO", "COOPERATIVA", "CANAL", "CAMPANHA", "STATUS", "DATAACAO", "HORAACAO"], linhas


TENTLIG = ["CHAVE", "CONTRATO", "TELEFONE", "TIPO_TELEFONE", "DATALIGACAO", "HORALIGACAO", "DURACAO",
           "RESULTADO", "COD_RESULTADO", "CAMPANHA", "COOPERATIVA", "FASE", "FAIXA_ATRASO", "CPF_CNPJ",
           "ORIGEM", "TENTATIVA", "DISCADOR", "FILA", "ID_OPERADOR", "NOME_OPERADOR", "SUPERVISOR"]


def tentlig(inicio, quantidade, operador=False, sem_nome=(), repetir=None):
    linhas = []
    for n in range(quantidade):
        i = inicio + n
        id_op, nome_op, sup = ("", "", "")
        if operador:
            id_op, nome_op, sup = f"t1000{n + 1}", f"Operador Exemplo 0{n + 1}", "t90001"
            if i in sem_nome:
                nome_op = ""
        linhas.append([chave(repetir if (operador and n == 0 and repetir) else i), f"{100000 + i}",
                       f"(00) 90000-{i:04d}", "CELULAR", DIA.strftime("%d/%m/%Y"), None, 35 + i,
                       "ATENDIDA" if operador else "NAO ATENDE", 10 + n, "CAMPANHA EXEMPLO",
                       COOPS[i % 3], "PRE-JUDICIAL", "31-60", f"000.000.{i:03d}-00", "MAILING", 1,
                       "PREDITIVO", "FILA 01", id_op, nome_op, sup])
    return linhas


TEMPOS = ["TEMPO_LOGADO", "TEMPO_DISPONIVEL", "TEMPO_FALADO", "TEMPO_POS_ATENDIMENTO", "TEMPO_PAUSA",
          "PAUSA_BANHEIRO", "PAUSA_LANCHE", "PAUSA_TREINAMENTO", "PAUSA_FEEDBACK", "PAUSA_SISTEMA",
          "TEMPO_PREVIEW", "TEMPO_ESPERA", "TEMPO_TABULANDO", "TEMPO_OCIOSO"]


def operadores():
    # (ID operador, ID supervisor, nome como sai no relatório)
    casos = [
        ("t10001", "t90001", "Operador Exemplo 01"),          # já vem certo
        ("", "", "Operadora Exemplo Conceição"),               # resolvido pela lista (sem acento lá)
        ("10-003", "90-001", "Operador  Exemplo 03"),         # ID inválido e espaço duplo: resolvido
        ("10-004", "", "Operador Exemplo 04"),                 # fora da lista e com '-': removido
        ("", "", "Operador Novo 05"),                          # fora da lista: vai em vermelho e sai
        ("t10006", "t90002", "Operador Exemplo Desligado"),    # está na aba Configuração: sai
        ("t10007", "t90002", "Operador Exemplo 07"),          # já vem certo
    ]
    linhas = []
    for n, (id_op, id_sup, nome) in enumerate(casos):
        tempos = [28800 - n * 60, 3600 + n * 30, 14400 + n * 120, 1800, 2700, 600, 1200, 0, 300, 120,
                  60, 900, 450, 30]
        if n == 6:
            tempos[3] = "-"                                    # vira "-" depois da conversão
        linhas.append([DIA, id_op, id_sup, 80500 + n * 100, 171500 + n * 100, "EQUIPE A"]
                      + tempos + [nome, 6])
    cab = ["DATA", "ID_OPERADOR", "ID_SUPERVISOR", "HORA_LOGIN", "HORA_LOGOUT", "EQUIPE"] + TEMPOS \
        + ["NOME_OPERADOR", "Jornada"]
    return cab, linhas


LISTA = [
    ("Operador Exemplo 01", "t10001", "t90001"),
    ("OPERADORA EXEMPLO CONCEICAO", "t10002", "t90001"),
    ("Operador Exemplo 03", "t10003", "t90002"),
    ("Operador Exemplo Desligado", "t10006", "t90002"),
    ("Operador Exemplo 07", "t10007", "t90002"),
]

COMO_USAR = [
    "Preparador de Relatórios — como usar",
    "",
    "1. Cole cada relatório exportado na aba de mesmo nome (Mailing, Massivas, TentLig Discador,",
    "   TentLig Operadores, Operadores). Pode colar com a linha em branco do topo: as rotinas tiram.",
    "2. No Menu, clique no botão do relatório. Cada rotina avisa quando termina.",
    "3. Copie o resultado e poste no ambiente de destino.",
    "4. No fim do dia, 'Limpar Relatórios' zera as abas (pede confirmação).",
    "",
    "Abas de apoio:",
    "- Lista Operadores: nome, ID do operador e ID do supervisor. Nomes novos entram no fim, em vermelho.",
    "- Configuração: operadores que não devem constar no relatório de operadores (coluna A).",
    "",
    "Com os dados deste exemplo, o esperado é:",
    "- Mailing: 12 linhas -> 8 (2 sem contrato, 2 com chave curta).",
    "- Massivas: 10 linhas com DATAACAO em yyyymmdd e HORAACAO de 08:00:00 a 08:00:09.",
    "- TentLig: 6 do discador + 4 dos operadores (1 sem nome sai) - 1 chave repetida = 9 na aba TentLig.",
    "- Operadores: 7 linhas -> 4. Entram em vermelho na Lista: Operador Exemplo 04 e Operador Novo 05.",
    "  Tempos em hh:mm:ss, horas de login/logout em hh:mm:ss e Jornada = 8,8.",
]


def gerar():
    wb = Workbook()
    menu = wb.active
    menu.title = "Menu"
    menu["A2"] = "Importe os módulos de vba/ e rode a macro CriarMenu para montar os botões."
    menu["A2"].font = Font(italic=True)

    aba(wb, "Mailing", "7030A0", *mailing(), linha_em_branco=True)
    aba(wb, "Massivas", "1F4E79", *massivas(), linha_em_branco=True)
    for row in wb["Massivas"].iter_rows(min_row=3, min_col=7, max_col=7):
        row[0].number_format = "dd/mm/yyyy"
    aba(wb, "TentLig Discador", "FFC000", TENTLIG, tentlig(1, 6), linha_em_branco=True)
    aba(wb, "TentLig Operadores", "843C0C", TENTLIG,
        tentlig(101, 5, operador=True, sem_nome=(103,), repetir=2), linha_em_branco=True)
    cab, linhas = operadores()
    ws = aba(wb, "Operadores", "92D050", cab, linhas)
    for row in ws.iter_rows(min_row=2, max_col=1):
        row[0].number_format = "dd/mm/yyyy"
    aba(wb, "TentLig", "F4B6E0")
    aba(wb, "Lista Operadores", "C00000", ["NOME", "ID_OPERADOR", "ID_SUPERVISOR"], LISTA)
    cfg = aba(wb, "Configuração", "7F7F7F", ["Operadores a remover do relatório"],
              [["Operador Exemplo Desligado"]])
    cfg.column_dimensions["A"].width = 40
    cfg["B1"] = "Um nome por linha. Comparação sem acento, sem maiúsculas e sem espaço duplicado."
    cfg["B1"].alignment = Alignment(wrap_text=False)

    ajuda = wb.create_sheet("Como usar")
    ajuda.sheet_properties.tabColor = "808080"
    for i, texto in enumerate(COMO_USAR, start=1):
        ajuda.cell(row=i, column=1, value=texto)
    ajuda["A1"].font = Font(bold=True, size=13)
    ajuda.column_dimensions["A"].width = 110

    for nome in ("Menu", "Como usar"):
        wb[nome].sheet_view.showGridLines = False
    wb.save(SAIDA)
    print(f"Gerado: {SAIDA}")


if __name__ == "__main__":
    gerar()
