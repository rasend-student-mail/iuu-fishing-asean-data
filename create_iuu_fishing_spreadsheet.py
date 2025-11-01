import pandas as pd
import xlsxwriter

def create_iuu_fishing_spreadsheet():
    # Create a new Excel workbook and add a worksheet for each country
    workbook = xlsxwriter.Workbook('IUU_FISHING_ASEAN_2014-2024_STATISTICS.xlsx')

    # Define the countries
    countries = ['Indonesia', 'Vietnam', 'Philippines', 'Malaysia', 'Cambodia']
    
    # Create a worksheet for each country
    for country in countries:
        worksheet = workbook.add_worksheet(country)
        # Add data and formatting here
        # (e.g., colored headers, data visualization)

    # Create a Summary sheet
    summary_worksheet = workbook.add_worksheet('Summary')
    # Add summary data and formatting here

    # Close the workbook
    workbook.close()

if __name__ == "__main__":
    create_iuu_fishing_spreadsheet()