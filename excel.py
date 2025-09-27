from openpyxl import Workbook

#1- criando o Workbook
wb = Workbook()
name = 'files/test.xlsx'

#2- utilizando o Worksheet
ws1 = wb.active
ws1.title = 'Planilha01' #aba da planilha

#3-  adicionando dados na planilha
data = [
    ['Nome', 'Idade', 'Cidade'], #colunas
    ['Daniely', 25, 'Maceió'],#linhas
    ['Daniely', 24, 'Maceió'],
    ['Daniely', 23, 'Maceió']   
]
for line in data:
    ws1.append(line)

wb.save(filename=name)
