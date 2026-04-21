"""Envio de planilha por email."""

import smtplib
from email.message import EmailMessage


def enviar_email():
    """Envia a planilha como anexo por email."""
    msg = EmailMessage()
    msg['Subject'] = 'Relatório de Contas'
    msg['From'] = 'morganafassis.310303@gmail.com'
    msg['To'] = 'm.beatriz.310303@gmail.com'

    msg.set_content('Segue a planilha de contas a pagar.')

    # Anexar planilha
    with open('contas_a_pagar.xlsx', 'rb') as arquivo:
        msg.add_attachment(
            arquivo.read(),
            maintype='application',
            subtype='vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            filename='contas_a_pagar.xlsx'
        )

    # Conexão com Gmail
    with smtplib.SMTP_SSL('smtp.gmail.com', 465) as smtp:
        smtp.login('morganafassis.310303@gmail.com', 'bxho ywnb eaau ilmw')
        smtp.send_message(msg)


if __name__ == "__main__":
    enviar_email()
