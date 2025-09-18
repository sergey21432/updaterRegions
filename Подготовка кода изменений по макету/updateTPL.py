import xlwings as xw
import time
from modService import *
import os
import sys
import re
from vbaScripts import *
# import tkinter as tk
from tkinter import filedialog

start_time = time.time()

dictFormats = {
    '0,00': '#,##0.00',
    '0,00%': '0.00%'
}

blnFix = False
typeExcel = True

dictMod = {
    'range': ['Range' if typeExcel else 'range'][0],
    'formula': ['Formula' if typeExcel else 'formula'][0],
    'colWidth': ['ColumnWidth' if typeExcel else 'colWidth'][0],

}


def getRow(wsNm, row):
    "возвращает строку динамики для относительных координат"
    addsWs = addsWb[wsNm]
    addRows = [num for num in list(addsWs.keys()) if num <= row]
    if addRows:
        addRow = int(max(addRows))
    else:
        addRow = None
    return addRow


def getAddNm(wsNm, addRow, force=False):
    "возвращает имя динамики для ссылки"
    addsWs = addsWb[wsNm]
    nm = getNameRng(addsWs, addRow)
    rowAdd = 'row' + nm
    if typeExcel:
        definition = f"{rowAdd} = ws.range(\"{nm}\").row"
    else:
        definition = f"{rowAdd} = ws.range('{nm}').row + 1;"
    if rowAdd not in arrUsedAdds:
        arrUsedAdds.append(rowAdd)
        addAxe.append(definition)
    if force:
        return definition
    else:
        return rowAdd


def doFix(cell, mode):
    "вносит изменения в формулы и значения ячеек"
    opt = cell.api
    adr = cell.address.replace('$', '')
    adr = fixAdr(adr)
    end = ['' if typeExcel else ';'][0]

    val = cell.value
    # blnClear = str(val == '').lower().replace('false', '')
    if mode == 'findRedText':
        if opt.HasFormula:
            fixVal.append(
                f"ws.range({adr}).formula = {fixAdr(cell.formula, True)}{end}")
        elif val:
            fixVal.append(
                f"ws.{dictMod['range']}({adr}).value = {fixValue(val)}{end}")
    elif mode == 'findYellow':
        if typeExcel:
            fixColor.append(
                f"modServiceModule_this.makeYellow ws.range({adr})")
        else:
            fixColor.append(f"ws.range({adr}).makeYellow();")
    elif mode == 'findCyan':
        if typeExcel:
            fixColor.append(f"modServiceModule_this.makeCyan ws.range({adr})")
        else:
            fixColor.append(f"ws.range({adr}).makeCyan();")
    elif mode == 'findGreen':
        if typeExcel:
            fixColor.append(
                f"modServiceModule_this.makeGreen ws.range({adr})")
        else:
            fixColor.append(f"ws.range({adr}).makeGreen();")
    elif mode == 'findClear':
        if typeExcel:
            fixColor.append(
                f"ws.range({adr}).ClearContents")
        else:
            fixVal.append(f"ws.range({adr}).clear();")
    elif mode == 'findNew':
        val = fixRow(cell.value)
        qDef = getQuot()
        q = ["`" if '${' in val else qDef][0]

        addAxe.append(
            f"ws.range({q + val}:{val + q}).name = {qDef}rngCopy{qDef}{end}")
        if typeExcel:
            ptyNm = ['EntireRow' if val.isdigit() else 'EntireColumn'][0]
            addAxe.append(
                f'ws.range({qDef}rngCopy{qDef}).copy\nws.range({adr}).{ptyNm}.Insert')
        else:
            addAxe.append(
                f"ws.insertEtalonBlock(ws.range({adr}), 'rngCopy', 1, false);")
        # ToDo: поправить очистку, если столбец вставки не сходится с эталоном
        axe = [re.findall(r"[A-Z]+", adr)[0] if not val.isdigit()
               else str(cell.row)][0]

        if typeExcel:
            clear = f"For Each rng In Intersect(ws.range({q + axe}:{axe + q}), ws.usedRange).Cells\n\tIf not rng.locked or rng.Interior.ColorIndex = colorYellow Then rng.ClearContents\nNext rng"
        else:
            clear = f"for (const rng of ws.range({q + axe}:{axe + q}).intersect(ws.usedRange)) " +\
                "{\n\tif (!rng.locked) rng.clear();\n}"
        addAxe.append(clear)

        # ставим высоту/ширину на новую строчку
        ptyNm = ['rowHeight' if val.isdigit() else dictMod['colWidth']][0]
        if typeExcel:
            numAxe = int([cell.row_height if val.isdigit()
                          else cell.column_width][0])
        else:
            numAxe = int([cell.row_height * 1.3 if val.isdigit()
                          else cell.column_width * 1.15][0])
        addAxe.append(
            f"ws.range({q + axe}:{axe + q}).{ptyNm} = {numAxe}{end}")

        # если было добавление до кнопки добавления динамик, то надо переназначить переменную
        if axe.isdigit():
            for row in [num for num in list(addsWs.keys()) if num > int(axe)]:
                addAxe.append(getAddNm(wsNm, row, True))
        addAxe.append("\n")

        # ToDo:добавление нескольких строк/столбцов в одном скрипте
    elif mode == 'format':
        fixFormat.append(
            f"ws.range({adr}).format = '{dictFormats[cell.number_format]}';")
    elif mode == 'findFill':
        val = fixRow(cell.value)
        qDef = getQuot()
        q = ["`" if '${' in val else qDef][0]
        fixFill.append(
            f"ws.range({q + val}:{val + q}).name = {qDef}rngCopy{qDef}{end}")
        if typeExcel:
            fixFill.append(
                f'ws.range({qDef}rngCopy{qDef}).copy ws.range({adr}){end}')
        else:
            fixFill.append(
                f'ws.range({qDef}rngCopy{qDef}).copy(ws.range({adr})){end}')

        # ToDo: поправить очистку, если столбец вставки не сходится с эталоном
        axe = [re.findall(r"[A-Z]+", adr)[0] if not val.isdigit()
               else str(cell.row)][0]
        if typeExcel:
            clear = f"For Each rng In Intersect(ws.range({q + axe}:{axe + q}), ws.usedRange).Cells\n\tIf not rng.locked Then rng.ClearContents\nNext rng"
        else:
            clear = f"for (const rng of ws.range({q + axe}:{axe + q}).intersect(ws.usedRange)) " +\
                "{\n\tif (!rng.locked) rng.clear();\n}"
        fixFill.append(clear)

        # ставим высоту/ширину на новую строчку
        if typeExcel:
            fixFill.append(
                f"ws.Range({adr}).{['EntireRow' if val.isdigit() else 'EntireColumn'][0]}.Hidden = False")
        ptyNm = ['rowHeight' if val.isdigit() else dictMod['colWidth']][0]
        numAxe = int([cell.row_height if val.isdigit()
                      else cell.column_width][0])
        fixFill.append(
            f"ws.Range({adr}).{ptyNm} = {numAxe}")


def fixRow(val):
    "вносит изменения в строку с учетом динамики"
    if (isinstance(val, str) and val.isdigit() or isinstance(val, float) or isinstance(val, int)):
        numInt = int(val)
        wsNm = ws.name
        addRow = getRow(wsNm, numInt)
        if addRow:
            rowAdd = getAddNm(wsNm, addRow)
            diffRow = int(val) - addRow
            val = '${' + \
                f"{rowAdd}{[(' + ' + str(diffRow)) if diffRow > 0 else ''][0]}" + '}'
        else:
            val = str(numInt)
    return val


def fixValue(val):
    quot = getQuot()
    if isinstance(val, str):
        val = quot + fixEmptyChr(val) + quot
    return val


def getQuot():
    return ['"' if typeExcel else "'"][0]


def fixAdr(adr, formula=False):
    "меняет формулы с учетом строки динамик"
    blnFix = False
    if typeExcel:
        adr = adr.replace('"', '""')

    if re.search(adrFullMask, adr):
        adr = fixFullAdr(adr)
        blnFix = True

    matches = re.findall(adrLieMask, adr)
    for match in matches:
        if "!" in match:
            continue
        num = re.findall(rowMask, match)[0]
        numInt = int(num)
        addRow = getRow(wsNm, numInt)
        if addRow:
            rowAdd = getAddNm(wsNm, addRow)
            diffRow = numInt - addRow
            if typeExcel:
                q = '\"\"'
                adr = adr.replace(match, match.replace(num, '" & ' +
                                                       f"{rowAdd}{[(' + ' + str(diffRow)) if diffRow > 0 else ''][0]}" + ' & "'))
            else:
                adr = adr.replace(match, match.replace(num, '${' +
                                                       f"{rowAdd}{[(' + ' + str(diffRow)) if diffRow > 0 else ''][0]}" + '}'))
            blnFix = True

    if blnFix and not typeExcel:
        quot = "`"
    else:
        quot = getQuot()

    if formula and not typeExcel:
        adr = adr[1:]
    return quot + adr + quot


def fixFullAdr(fullAdr):
    matches = re.findall(adrFullMask, fullAdr)
    for rec in matches:
        wsNm = re.findall(r"[а-яА-ЯёЁ1-9 _.()]+", rec)[0]
        setAdds(wb.sheets(wsNm))

        addsWs = addsWb[wsNm]
        if not addsWs:
            continue

        newRec = rec  # .replace("'", "\\'")
        for adrs in re.findall(adrMask, newRec):
            row = int(re.findall(rowMask, adrs)[0])
            if not row:
                continue

            addRows = [num for num in list(addsWs.keys()) if num <= row]
            if not addRows:
                continue

            addRow = int(max(addRows))
            if addRow:
                diffRow = row - addRow
                if typeExcel:
                    q = '"'
                    rowAdd = f"wb.worksheets({q + wsNm + q}).range({q + getNameRng(addsWs, addRow) + q}).row"
                    corrRow = [(' + ' + str(diffRow))
                               if diffRow > 0 else ''][0]
                    newRec = newRec.replace(adrs, adrs.replace(str(row),
                                                               '" & ' + rowAdd + corrRow + ' & "'))
                else:
                    rowAdd = f"wb.worksheets('{wsNm}').range('{getNameRng(addsWs, addRow)}').row"
                    corrRow = [(' + ' + str(diffRow + 1))
                               if diffRow > 0 else ' + 1'][0]
                    newRec = newRec.replace(adrs, adrs.replace(str(row),
                                                               '${' + rowAdd + corrRow + '}'))
                blnFix = True
        if rec != newRec:
            fullAdr = fullAdr.replace(rec, newRec)
    return fullAdr


def getNameRng(addsWs, addRow):
    """получает имя именованного диапазона"""
    try:
        return addsWs[addRow][1].name
    except:
        return 'undefined!!!'


def dictAddSet(dct, arrAdr, ws):
    for adr in arrAdr:
        cell = ws.range(adr)
        dct[cell.row] = (cell.address, cell.name, cell.column)


def setAdds(ws):
    wsNm = ws.name
    if not wsNm in addsWb:
        arrAdds = wb.macro('findAdds')(ws)
        addsWs = {}
        if arrAdds:
            dictAddSet(addsWs, arrAdds, ws)
        addsWb[wsNm] = addsWs


def setCheck(macro):
    arr = wb.macro(macro)(ws)
    if arr:
        for adr in arr:
            cell = ws.range(adr)
            doFix(cell, macro)


if getattr(sys, 'frozen', False):
    dirM = os.path.dirname(sys.executable)
elif __file__:
    dirM = os.path.dirname(__file__)
fRes = 'update.txt'
deleteFile(dirM, [fRes])


with xw.App(visible=False) as app:
    app.screen_updating = False
    app.calculation = "manual"

    fNm = filedialog.askopenfilename(title="Выберите файл ТЗ")
    with xw.Book(fNm) as wb:
        addsWb = {}  # словарь с кнопками добавления
        # маски
        addMask = r'добавить'
        adrFullMask = r"'[а-яА-ЯёЁ1-9 _.()]+'![A-Z$]+\d+|[а-яА-ЯёЁ1-9 _.()]+![A-Z$]+\d+"
        adrLieMask = r'[A-Z!$]+\d+'
        adrMask = r'[A-Z$]+\d+'
        rowMask = r'\d+'

        module = wb.api.VBProject.VBComponents.Add(1)
        scripts = unMergeWs + findAdds + findRedText + findFill +\
            findYellow + findCyan + findGreen + findNew + findFormat + findClear
        module.CodeModule.AddFromString(scripts)
        for ws in wb.sheets:
            if ws.visible == -1:
                main = []
                addAxe = []
                fixVal = []
                fixColor = []
                fixFormat = []
                fixFill = []
                fixEnd = []

                # собираем данные по листу
                wb.macro('unMergeWs')(ws)
                setAdds(ws)
                arrUsedAdds = []

                wsNm = ws.name
                addsWs = addsWb[wsNm]

                main.append(
                    [f'Set ws = wb.Worksheets("{wsNm}")' if typeExcel else f"ws = wb.worksheets('{wsNm}');"][0])
                if typeExcel:
                    main.append('modServiceModule_this.UNPROTECT_SHEET ws')

                setCheck('findRedText')
                setCheck('findYellow')
                setCheck('findCyan')
                setCheck('findGreen')
                setCheck('findNew')
                setCheck('findFormat')
                setCheck('findClear')
                setCheck('findFill')

                if typeExcel:
                    fixEnd.append(
                        'modServiceModule_this.PROTECT_SHEET ws, True')

                log(main, fRes)
                log(addAxe, fRes)
                log(fixFill + ['\n'], fRes)
                log(fixColor + ['\n'], fRes)
                log(fixFormat + ['\n'], fRes)
                log(fixVal + ['\n'], fRes)
                log(fixEnd + ['\n'], fRes)

        app.screen_updating = True
        app.calculation = "automatic"
        print(time.time() - start_time)
