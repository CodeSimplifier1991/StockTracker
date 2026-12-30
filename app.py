from openpyxl import Workbook, load_workbook
import pdfplumber


with pdfplumber.open('WH_ContractNote_NT2210268.pdf') as pdf:
    first_page = pdf.pages[0]
    text = first_page.extract_text()
    print(text)
    
# def create_excel_file(file_path):
    # Create a new workbook and select the active worksheet
    workbook = Workbook()
    sheet = workbook.active

    # Headers for the Excel file
    sheet['A1'] = 'TradeDate'
    sheet['B1'] = 'StockType'
    sheet['C1'] = 'StockCode'
    sheet['D1'] = 'TradeType'
    sheet['E1'] = 'NumOfUnits'
    sheet['F1'] = 'StockBalance'
    sheet['G1'] = 'UnitPrice'
    sheet['H1'] = 'TradeValue'
    sheet['I1'] = 'TradeFee'
    sheet['J1'] = 'TotalTradeIncFee'
    sheet['K1'] = 'OrderNumber'
    
    # Actual data to be written to the Excel file
    sheet['A2'] = '14/4/2025'
    sheet['B2'] = 'Stock'
    sheet['C2'] = 'AAPL'
    sheet['D2'] = 'Buy'
    sheet['E2'] = 10
    sheet['F2'] = 100
    sheet['G2'] = 150.00
    sheet['H2'] = sheet['E2'].value * sheet['G2'].value  # TradeValue = NumOfUnits * UnitPrice
    sheet['I2'] = 5.00  # TradeFee
    sheet['J2'] = sheet['H2'].value + sheet['I2'].value  # TotalTradeIncFee = TradeValue + TradeFee

    # Save the workbook to the specified file path
    workbook.save(file_path)
    
# create_excel_file('Stock_data.xlsx')
