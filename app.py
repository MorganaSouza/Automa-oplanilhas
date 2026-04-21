
# Bônus - Enviar informações e dados por e-mail, whatsapp ou telegram


"""Script para leitura de dados de uma planilha Excel."""

from openpyxl import load_workbook, Workbook

# Ler dados de qualquer planilha
def ler_planilha():
    """Carrega a planilha e imprime os dados linha por linha."""
    planilha_vendas = load_workbook('vendas_de_lanches.xlsx')
    pagina_vendas = planilha_vendas['Sheet']

    for linha in pagina_vendas.iter_rows(values_only=True):
        print(linha)


if __name__ == "__main__":
    ler_planilha()


# Automatizar entrada de dados em planilhas
# Inserir dados de qualquer fonte (Word, Banco de dados, Outros sistemas) --> Planilha
planilha_contas = Workbook()
pagina1 = planilha_contas.active

with open('anotações.txt', 'r', encoding='utf-8') as arquivo:
    for linha_txt in arquivo:
        pagina1.append(linha_txt.split(','))

planilha_contas.save('contas_a_pagar.xlsx')
