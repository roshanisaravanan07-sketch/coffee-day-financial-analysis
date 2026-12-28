"""Reads calculated values from the workbook so the report and slides always match it."""
import openpyxl, json, os
ROOT=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
wb=openpyxl.load_workbook(f'{ROOT}/Coffee_Day_Financial_Model.xlsx',data_only=True); R=json.load(open(f'{ROOT}/data/rowmap.json'))
Y=['FY18','FY19','FY20','FY21','FY22','FY23','FY24','FY25','FY26']
def h(sh,k): return [wb[sh].cell(R[sh][k],3+i).value for i in range(9)]
def f(sc,k): return [wb['Model_'+sc][f'{c}{R["Model_"+sc][k]}'].value for c in 'CDEF']
def cell(sh,a): return wb[sh][a].value
