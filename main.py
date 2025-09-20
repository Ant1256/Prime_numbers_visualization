from calendar import prmonth
from textwrap import fill
import openpyxl as xl
import openpyxl.styles as xl_style

def generate_prime_nbs(x):
    prime_nbs = [2]
    count = 2
    while len(prime_nbs) < x:
        count += 1
        is_prime = True
        for i in range(len(prime_nbs)):
            if count % prime_nbs[i] == 0:
               is_prime = False
        if(is_prime):
            prime_nbs.append(count)
    
    return prime_nbs

def lettre_suivante(lettre):
    all_letters = ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S", "T", "U", "V", "W", "X", "Y", "Z"]
    if(lettre == "Z"):
        return "AA"
    elif(lettre[-1] == "Z"):
        return lettre_suivante(lettre[:-1]) + "A"
    else:
        for i in range(len(all_letters)):
            if all_letters[i] == lettre[-1]:
                return lettre[:-1] + all_letters[i + 1]
    return "C"

def fill_cell(sheet, cell, color):
    cell_color = xl_style.PatternFill(fill_type="solid", start_color=color)
    sheet[cell].fill = cell_color

def nb_premiers(x):
    prime_nbs = generate_prime_nbs(x)
    bin_prime_nbs = []

    current_letter = "A"

    wb = xl.load_workbook("nombres_premiers.xlsx")
    ws = wb.active

    for i in prime_nbs:
        bin_prime_nbs.append(bin(i)[2:])
    
    for bin_num_index in range(len(bin_prime_nbs)):
        current_letter = "A"
        for letter_index in range(len(bin_prime_nbs[bin_num_index]) -1, -1, -1):
            current_cell = current_letter + str(bin_num_index + 1)
            print(current_cell)
            if(bin_prime_nbs[bin_num_index][letter_index] == "0"):
                fill_cell(ws, current_cell , "FFFFFF")
            else:
                fill_cell(ws, current_cell, "000000")
            current_letter = lettre_suivante(current_letter)
    
    wb.save("nombres_premiers.xlsx")

nb_premiers(100)