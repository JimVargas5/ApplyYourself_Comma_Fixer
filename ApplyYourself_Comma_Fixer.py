# -*- coding: utf-8 -*-
"""
Created on Mon Jul  7 14:46:56 2025

@author: HVargas
"""

'''
SUMMARY OF PURPOSE

Script for formatting excel data from ApplyYourself output.
The primary issue to be solved is the 'comma-splitting problem.'
The output splits a column every time there is a comma in a text field, resulting in extra
columns pushed to the right.
Because there is no way of knowing how many columns an applicant will write into the text
fields of their application, there is no way of pre-emptively knowing where or how many
extra columns will be added as a result of this problem.
This code seeks to solve that problem.
'''
##############################################################
##############################################################
# READ INSTRUCTIONS
##############################################################
##############################################################
'''
INSTRUCTIONS

The input excel file NEEDS TO BE IN THE SAME FOLDER AS THIS PYTHON PROGRAM.

To use the program:
Change the variable below called:
file_name
to be EXACTLY the first part of the input and what the output excel files are called.
You do not need to add an underscore and "raw" to the end for the raw input file name.
Examples:
    ~OMITTED

After that, save this python file (ctrl+S) and then run the pogram.
ALWAYS save the python file to get it to run properly.
    
If you get an error that reads
FileNotFoundError: [Errno 2] No such file or directory: ...
then you didn't type the name of the input excel file properly or you didn't put
the input excel file in the same folder as this python program.   
'''







##############################################################
##############################################################
# CHANGE THIS PART

file_name = "~OMITTED"

##############################################################
##############################################################

input_file_name = file_name + "_raw.xlsx"
output_file_name = file_name + "_code.xlsx"










##############################################################
##############################################################
# MAIN CODE
##############################################################
##############################################################
import pandas as pd
import numpy as np

df = pd.read_excel(input_file_name)
df.replace(np.nan, "\"\"", inplace=True)
df_matrix = df.to_numpy()

def CellVal(cell):
    return cell.values[0]

def IsFullCell(cell_contents):
    if cell_contents[0]=="\"" and cell_contents[-1]=="\"":
        return True
    return False

def IsOpener(cell_contents):
    if cell_contents[0]=="\"" and cell_contents[-1] !="\"":
        return True
    return False

def IsCloser(cell_contents):
    if cell_contents[0] !="\"" and cell_contents[-1]=="\"":
        return True
    return False
    
def ConcatRecurs(row_item, col, cell):
    cell += str(row_item[col])
    if not IsCloser(str(row_item[col])):
        cell += ","
        return ConcatRecurs(row_item, col+1, cell)
    return cell
    


m=df_matrix.shape[0]
n=df_matrix.shape[1]
blank_matrix = np.ndarray((m,n), dtype=object)

for row in range(m):
    blank_row = []
    for col in range(n): 
        current_cell = str(df_matrix[row][col])
        new_cell = ""
        if IsOpener(current_cell):
            new_cell += ConcatRecurs(df_matrix[row], col, new_cell)
            blank_row.append(new_cell)
        elif IsFullCell(current_cell):
            blank_row.append(current_cell)
    blank_row += ["\"" for x in range(len(blank_row),n)]
    blank_row = np.array(blank_row)
    blank_matrix[row] = blank_row


df_new = pd.DataFrame(blank_matrix, columns=df.columns)
df_new.to_excel(output_file_name)

print(file_name, "done")