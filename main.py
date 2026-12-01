# Aula10 - Resolucao: Totalizador de Gastos

from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import Font
from fpdf import FPDF

'''1. Abrir o arquivo gastos.xlsx.
      Percorrer as linhas a partir da linha 2 e somar todos os valores da coluna B.
      Escrever na linha seguinte ao último registro:
      Coluna A: "Total"
      Coluna B: o valor total somado.
      Salvar as alterações na própria planilha.'''
def sum_total():
   path_spreadsheet = Path('gastos.xlsx')

   wb = load_workbook(path_spreadsheet, data_only=True)
   ws = wb.active

   if not wb:
      exit()         

   total = 0
   for line in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=2, values_only=True):
      total += float(line[0])

   last_line = ws.max_row + 1
   ws[f'A{last_line}'] = 'Total'
   ws[f'B{last_line}'] = f'{total:.2f}'

   wb.save(path_spreadsheet)

'''2. Gerar o Comprovante (fpdf2):
      Criar um arquivo PDF (comprovante.pdf).
      Adicionar:
      Um título: "Fechamento de Despesas".
      Uma frase informativa com o resultado:
      "O total de despesas apurado foi de: R$ <valor_somado>."
      Salvar o arquivo no mesmo diretório.'''
def generate_receipt():
   pass

if __name__ == '__main__':
   # sum_total()
   generate_receipt()