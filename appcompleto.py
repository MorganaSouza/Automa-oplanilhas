"""Automação completa: leitura, criação, estilização e envio de planilha por email."""

import smtplib
from email.message import EmailMessage

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment

def ler_planilha():
    """Lê e imprime dados de uma planilha existente."""
    planilha_vendas = load_workbook('vendas_de_lanches.xlsx')
    pagina_vendas = planilha_vendas['Sheet']

    for linha_excel in pagina_vendas.iter_rows(values_only=True):
        print(linha_excel)


def criar_planilha():
    """Cria uma nova planilha a partir de um arquivo .txt."""
    planilha_contas = Workbook()
    pagina = planilha_contas.active

    with open('anotações.txt', 'r', encoding='utf-8') as arquivo:
        for linha_txt in arquivo:
            dados = linha_txt.strip().split(',')
            pagina.append(dados)

    planilha_contas.save('contas_a_pagar.xlsx')


def estilizar_planilha():
    """Aplica estilos na planilha criada."""
    planilha = load_workbook('contas_a_pagar.xlsx')
    aba = planilha.active

    # Cabeçalho
    for cell in aba[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="4F81BD", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")

    # Largura automática
    for coluna in aba.columns:
        max_length = 0
        coluna_letra = coluna[0].column_letter

        for cell in coluna:
            if cell.value:
                max_length = max(max_length, len(str(cell.value)))

        aba.column_dimensions[coluna_letra].width = max_length + 2

    # Cores por status
    for linha in aba.iter_rows(min_row=2):
        status = linha[4]

        if status.value == "Pendente":
            status.fill = PatternFill(start_color="FFC7CE", fill_type="solid")
        elif status.value == "Pago":
            status.fill = PatternFill(start_color="C6EFCE", fill_type="solid")

    planilha.save('contas_a_pagar_estilizada.xlsx')


def enviar_email():
    """Envia a planilha estilizada por email."""
    msg = EmailMessage()
    msg['Subject'] = 'Relatório de Contas'
    msg['From'] = 'morganafassis.310303@gmail.com'
    msg['To'] = 'meusdescartaveis@gmail.com'

    msg.set_content('Segue a planilha de contas a pagar.')

    with open('contas_a_pagar_estilizada.xlsx', 'rb') as arquivo:
        msg.add_attachment(
            arquivo.read(),
            maintype='application',
            subtype='vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            filename='contas_a_pagar_estilizada.xlsx'
        )

    try:
        with smtplib.SMTP_SSL('smtp.gmail.com', 465) as smtp:
            smtp.login('morganafassis.310303@gmail.com', 'bxho ywnb eaau ilmw')
            smtp.send_message(msg)
        print("Email enviado com sucesso.")
    except smtplib.SMTPException as erro:
        print("Erro ao enviar email:", erro)

if __name__ == "__main__":
    ler_planilha()
    criar_planilha()
    estilizar_planilha()
    enviar_email()
