
import xlsxwriter

# Criando o arquivo Excel
workbook = xlsxwriter.Workbook('calculos.xlsx')

# Configurando o recálculo automático
workbook.set_calc_mode('auto')

# Criando uma planilha
worksheet = workbook.add_worksheet('Inspeção')

# Dados da inspeção
dados = [
    ['Peça', 'Nominal', 'Medição'],
    ['A001', 10.00, 10.02],
    ['A002', 15.00, 15.08],
    ['A003', 20.00, 19.98],
]

# Formatação do cabeçalho
formato_cabecalho = workbook.add_format({
    'bold': True,
    'font_color': 'white',
    'bg_color': '#217346',
    'align': 'center',
    'border': 1
})

# Formatação numérica
formato_numero = workbook.add_format({
    'num_format': '0.00'
})

# Escrevendo o cabeçalho
worksheet.write_row(0, 0, dados[0], formato_cabecalho)

# Processando os dados
for linha, valores in enumerate(dados[1:], start=1):

    # Extraindo os valores
    peca, nominal, medicao = valores

    # Calculando a diferença em Python
    diferenca = medicao - nominal

    # Escrevendo os dados
    worksheet.write_row(linha, 0, valores)

    # Inserindo a fórmula e o resultado calculado
    worksheet.write_formula(
        linha, 3,
        f'=C{linha + 1}-B{linha + 1}',
        formato_numero,
        diferenca
    )

# Cabeçalho da coluna Diferença
worksheet.write('D1', 'Diferença', formato_cabecalho)

# Ajustando as colunas
worksheet.set_column('A:A', 15)
worksheet.set_column('B:D', 18, formato_numero)

# Finalizando o arquivo
workbook.close()

print('Planilha criada com sucesso!')
