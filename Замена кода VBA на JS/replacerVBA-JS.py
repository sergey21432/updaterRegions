# замена кода VBA на JS
from modService import *
import re

from difflib import SequenceMatcher

# import tkinter as tk
from tkinter import filedialog

dictPattern = {
    'coms': [r"('.*?\n)", re.MULTILINE],
    'func': [r"(Function .*?As .*?\n)"]
}

dictWord = {
    'Set': ''
}

maskVar = '[a-zA-Z0-9_]*'

varTypes = {}

sc = readFile('проц.txt', 'utf-8')

# правим комментарии
sc = re.sub(r"'(.*?$)", r"//\1", sc, flags=re.MULTILINE)
sc = re.sub(r"(_\n\s+)", "", sc, flags=re.MULTILINE)

# меняем заголовок функции и границы
func = re.findall(r"\n(.*?Function.*?\(.*?\) As .*?)\n", sc, re.DOTALL)[0]
if (func):
    nameFunc = re.findall(r"Function(.*?)\(", func)[0].replace(' ', '')
    allArgs = re.findall(
        r"\((.*?)\)", func, re.DOTALL)[0].replace('ByVal ', '').replace('ByRef ', '')
    arArg = re.findall(
        rf"({maskVar} As {maskVar})", allArgs)
    args = []
    for arg in arArg:
        argName = re.findall(rf"({maskVar}) As {maskVar}", arg)[0]
        argType = re.findall(rf"{maskVar} As ({maskVar})", arg)[0]
        args.append((argName, argType))
        varTypes[argName] = argType
    typeFunc = re.findall(rf"\) As ({maskVar})", func)[0]
    sc = re.sub(r"^(End Function)$", '}', sc, flags=re.MULTILINE)

headFunc = '/**\n'
for arg in args:
    headFunc += '\t* @param {' + arg[1] + '} ' + arg[0] + '\n'
headFunc += '\t* @return {' + typeFunc + '} ' + '\n*/\n' + nameFunc + '('

arrNameArgs = []
for arg in args:
    arrNameArgs.append(arg[0])
headFunc += ', '.join(arrNameArgs) + ') {\n'

sc = re.sub(r"\n(.*?Function.*?\(.*?\) As .*?)\n",
            headFunc, sc, flags=re.DOTALL)


# добавляем вместо OnError GoTo try
errPoint = re.findall(rf"On Error GoTo ({maskVar})", sc)
for err in errPoint:
    sc = re.sub(r"On Error GoTo " + err, "\ttry {", sc)
    sc = re.sub(rf"{err}:(.*?)(\n{maskVar}:)",
                r"\t} catch {\1\t}\2", sc, flags=re.DOTALL)

# если CleanUp пустой - удаляем
endPoint = re.findall(r"\}\n(" + maskVar + r"):\n}$", sc)
if (endPoint):
    endPoint = endPoint[0]
    sc = re.sub(rf"^\s+GoTo {endPoint}$", "", sc, flags=re.MULTILINE)
sc = re.sub(r"(}\n)" + maskVar + r":\n(}$)", r"\1\2", sc, flags=re.DOTALL)

# заменяем объявление переменных на let
rowVar = re.findall(rf"^\s+(Dim .*? As {maskVar})$", sc, re.MULTILINE)
for row in rowVar:
    vars = []
    for var in re.findall(rf"({maskVar} As {maskVar})", row):
        nameVar = re.findall(rf"({maskVar}) As {maskVar}", var)[0]
        typeVar = re.findall(rf"{maskVar} As ({maskVar})", var)
        varTypes[nameVar] = typeVar
        vars.append(nameVar)
    letVars = 'let ' + ';\nlet '.join(vars) + ';'
    sc = re.sub(row, letVars, sc)

# activate
for active in re.findall(rf"({maskVar}.Activate)", sc):
    activeVar = re.findall(rf"({maskVar}).Activate", active)[0]
    typeVar = varTypes.get(activeVar, None)
    if (typeVar == 'Worksheet'):
        sc = re.sub(rf"({maskVar}).Activate",
                    r"\1.wbBook.setActiveSheet(\1.name)", sc)

# value function
valsFunc = re.findall(rf"^\s+({nameFunc} = .*?)$", sc, re.MULTILINE)
for i, valFunc in enumerate(valsFunc):
    val = re.findall(rf"{nameFunc} = (.*?)$", valFunc, re.MULTILINE)[0]
    newValFunc = ''
    if i == 0:
        if len(valsFunc) > 1:
            newValFunc = 'let '
        else:
            newValFunc = 'const '
    newValFunc += f'res = {val};'
    sc = re.sub(valFunc, newValFunc, sc)

# copy and paste
sc = re.sub(r"(^[^\n]*?\.)Copy\n(.*?).(Paste.*?[^, _]$)",
            r"\1copy(\2)\n// \3", sc, flags=re.MULTILINE | re.S)

# корректировка номеров строк и столбцов


def corrNum(match):
    numCor = int(match.group(2).replace(' ', '')) + 1
    strCor = ""
    if (numCor > 0):
        strCor = "+ " + str(numCor)
    elif (numCor < 0):
        strCor = str(numCor)
    else:
        strCor = "+ 0"
    return match.group(1) + strCor + match.group(3)


sc = re.sub(r"(\" & .*?\.Row )([+-] \d+)(.*?\))", corrNum, sc)
sc = re.sub(r"(\" & )([^\"&]*?\.Row)([\) ](?![+-]).*?)", r"\1(\2 + 1)\3", sc)

sc = re.sub(r"(\" & .*?\.Column )([+-] \d+)(.*?\))", corrNum, sc)
sc = re.sub(r"(\" & )([^\"&]*?\.Column)([\) ](?![+-]).*?)",
            r"\1(\2 + 1)\3", sc)
sc = re.sub(r"\+ 0\b", r"", sc)

# корректировка имен
sc = re.sub(r"[^\s]*?\.Names(\([^\)]*?\)).RefersToRange",
            r"this.wbBook.namedRange\1", sc)


def corrCells(match):
    txt = match.group(2)
    if ('.Cells(' in txt):
        txt = re.sub(
            r"(\.Cells\()(.*?)([^_]$)", corrCells, txt, flags=re.MULTILINE | re.DOTALL)
    txt = re.sub(r"^(\d+)(,)", repNumCells1, txt)
    i = getIndxBlock(txt)
    newTxt = re.sub(r"(, )(\d+)$", repNumCells2, txt[:i])
    txt = newTxt + txt[i:]
    return match.group(1) + txt + match.group(3)


def repNumCells1(match):
    num = int(match.group(1))
    return str(num - 1) + match.group(2)


def repNumCells2(match):
    num = int(match.group(2))
    return match.group(1) + str(num - 1)


def getIndxBlock(txt):
    indx = -1
    for i in range(len(txt)):
        if txt[i] == ')':
            indx += 1
        elif txt[i] == '(':
            indx -= 1
        if indx == 0:
            return i


# корректировка номеров строк и столбцов в cells
sc = re.sub(r"(\.Cells\()(.*?)([^_]$)", corrCells,
            sc, flags=re.MULTILINE | re.DOTALL)

# корректировка Next ***
sc = re.sub(rf"(Next {maskVar})", r"}", sc)

# корректировка LCase ***


def corrLCase(match):
    txt = match.group(2)
    if ('LCase(' in txt):
        txt = re.sub(
            r"(LCase\()(.*?)([^_]$)", corrLCase, txt, flags=re.MULTILINE | re.DOTALL)
    i = getIndxBlock(txt)
    newTxt = txt[:i] + '.toLowerCase()'
    txt = newTxt + txt[i+1:]
    return txt + match.group(3)


sc = re.sub(r"(LCase\()(.*?)([^_]$)", corrLCase,
            sc, flags=re.MULTILINE | re.DOTALL)

# замена по словарю
for key, val in dictWord.items():
    sc = re.sub(r"\b" + key + r"\b", val, sc)
# ...
