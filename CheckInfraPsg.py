from config import *
from psgDB.scripts import *
from formMain import App
import psgDB.func as fn
import xlwings as xw
import os
import sys
import webbrowser
from modService import *
import time

# option = {'maskForm': 'ENERGY.CALC.NVV.TSO%',
#               'regName': 'Белгородская область',
#               'tbl': 'ee_calc_nvv_eias_%', 'schema': 'tpl_data_ee_ru_9_99'}
logWarn = 'warning.txt'
logPsg = 'logPostgre.txt'

if getattr(sys, 'frozen', False):
    dirM = os.path.dirname(sys.executable)
elif __file__:
    dirM = os.path.dirname(__file__)


def __main__():
    """главная функция"""
    try:
        global option
        option = appF.option

        if not option:
            return

        deleteFile(dirM, [logWarn, logPsg])
        with xw.App(visible=False) as app:
            for regCode in option['regs'].keys():
                start_time = time.time()

                regName = option['regs'][regCode]
                option['dictReg'] = {regCode: regName}
                option['regCode'] = regCode

                fileName = f'{regName}_{option["maskForm"]}_{option["tbl"]}.sql'
                fileXl = f'{regName}_{option["maskForm"]}_{option["tbl"]}.xlsx'
                deleteFile(dirM, [fileName, fileXl])

                wb = xw.Book("Инфра v.1.2.xlsx")

                ws = wb.sheets['regions']
                ws.range('maskForms').value = option['maskForm']
                ws.range('region_name').value = regName

                app.screen_updating = False
                app.calculation = "manual"

                fillXl(option, wb)

                app.calculate()
                checkData(wb, fileName)

                app.screen_updating = True
                app.calculation = "automatic"

                if option['execScript']:
                    execData(fileName)

                wb.save(fileXl)
                wb.close()

                print(time.time() - start_time)

            appF.endReg(fileName)
            # webbrowser.open(fileName)

        # appF.endMsg()
    except:
        appF.errorMsg('Произошла ошибка при сборе данных.')


def execData(fNm):
    """исполнение скрипта доработки инфры"""
    if os.path.exists(fNm):
        sc = readFile(fNm)
        if sc:
            fn.doRegion('', sc, option['dictReg'], True)


def fillXl(option, wb):
    """сбор данных"""
    fillIndxForm(option, wb)
    fillLPIndex(option, wb)
    fillTemplates(option, wb)
    fillTmplFiles(option, wb)
    fillTbls(option, wb)
    fillCols(option, wb)
    fillCons(option, wb)
    fillProc(option, wb)


def fillIndxForm(option, wb):
    """сбор данных index form"""
    devSc = getIndxForm(option['maskForm'])
    devData = fn.doRegion('eas_ru_9_99', devSc, dictDev)
    maskWs = 'index_forms'
    wsEt = wb.sheets[maskWs]
    fillData(devData, wsEt, 1, 2)
    if not devData:
        log(
            f"Нет данных {maskWs} на DEV-контуре. Проверьте правильность маски: {option['maskForm']}.", logWarn)

    regSc = getIndxForm(option['maskForm'], False)
    regData = fn.doRegion('eas_data_ru_X_XX', regSc, option['dictReg'])
    ws = wb.sheets['compare ' + maskWs]
    fillData(regData, ws, 1)


def fillLPIndex(option, wb):
    """сбор данных logical и physical index"""
    devSc = getLPIndex(option['maskForm'])
    devData = fn.doRegion('eas_ru_9_99', devSc, dictDev)
    maskWs = 'logical & physical'
    ws = wb.sheets[maskWs]
    fillData(devData, ws, 1, 6)
    if not devData:
        log(
            f"Нет данных {maskWs} на DEV-контуре. Проверьте правильность маски: {option['maskForm']}.", logWarn)

    regSc = getLPIndex(option['maskForm'], False)
    regData = fn.doRegion('eas_data_ru_X_XX', regSc, option['dictReg'])
    ws = wb.sheets['compare ' + maskWs]
    fillData(regData, ws, 1, 2)


def fillTemplates(option, wb):
    """сбор данных Templates и Templateoptions"""
    devSc = getTemplates(option['maskForm'])
    devData = fn.doRegion('postproc_ru_9_99', devSc, dictDev)
    maskWs = 'templates'
    ws = wb.sheets[maskWs]
    fillData(devData, ws, 1, 6)
    if not devData:
        log(
            f"Нет данных {maskWs} на DEV-контуре. Проверьте правильность маски: {option['maskForm']}.", logWarn)

    regSc = getTemplates(option['maskForm'], False)
    regData = fn.doRegion('p4e_postprocmanager_ru_X_XX',
                          regSc, option['dictReg'])
    ws = wb.sheets['compare ' + maskWs]
    fillData(regData, ws, 1, 1)


def fillTmplFiles(option, wb):
    """сбор данных TemplatesFiles"""
    devSc = getTmplFiles(option['maskForm'])
    devData = fn.doRegion('postproc_ru_9_99', devSc, dictDev)
    maskWs = 'template_files'
    ws = wb.sheets[maskWs]
    fillData(devData, ws, 1, 2)
    if not devData:
        log(
            f"Нет данных {maskWs} на DEV-контуре. Проверьте правильность маски: {option['maskForm']}.", logWarn)

    regSc = getTmplFiles(option['maskForm'], False)
    regData = fn.doRegion('p4e_postprocmanager_ru_X_XX',
                          regSc, option['dictReg'])
    ws = wb.sheets['compare ' + maskWs]
    fillData(regData, ws, 1, 0)


def fillTbls(option, wb):
    """сбор данных TPL data"""
    devSc = getTbls(option['tbl'], option['schema'])
    devData = fn.doRegion(option['schema'], devSc, dictDev)
    maskWs = 'tables'
    ws = wb.sheets[maskWs]
    fillData(devData, ws, 1, 2)
    if not devData:
        log(f"Нет данных {maskWs} на DEV-контуре. Проверьте правильность схемы \"{option['schema']}\" и маски таблицы: " +
            f'"{option["tbl"]}".', logWarn)

    maskSchema = option['schema'].replace('9_99', 'X_XX')
    regSc = getTbls(option['tbl'], maskSchema, False)
    regData = fn.doRegion(maskSchema, regSc, option['dictReg'])
    ws = wb.sheets['compare ' + maskWs]
    fillData(regData, ws, 1, 0)


def fillCols(option, wb):
    """сбор данных о столбцах в TPL data"""
    devSc = getCols(option['tbl'], option['schema'])
    devData = fn.doRegion(option['schema'], devSc, dictDev)
    maskWs = 'tbl_cols'
    ws = wb.sheets[maskWs]
    fillData(devData, ws, 1, 6)
    if not devData:
        log(f"Нет данных {maskWs} на DEV-контуре. Проверьте правильность схемы \"{option['schema']}\" и маски таблицы: " +
            f'"{option["tbl"]}".', logWarn)

    maskSchema = option['schema'].replace('9_99', 'X_XX')
    regSc = getCols(option['tbl'], maskSchema, False)
    regData = fn.doRegion(maskSchema, regSc, option['dictReg'])
    ws = wb.sheets['compare ' + maskWs]
    fillData(regData, ws, 1, 4)


def fillCons(option, wb):
    """сбор данных о constraint в TPL data"""
    devSc = getCons(option['tbl'], option['schema'])
    devData = fn.doRegion(option['schema'], devSc, dictDev)
    maskWs = 'tbl_cons'
    ws = wb.sheets[maskWs]
    fillData(devData, ws, 1, 6)
    if not devData:
        log(f"Нет данных {maskWs} на DEV-контуре. Проверьте правильность схемы \"{option['schema']}\" и маски таблицы: " +
            f'"{option["tbl"]}".', logWarn)

    maskSchema = option['schema'].replace('9_99', 'X_XX')
    regSc = getCons(option['tbl'], maskSchema, False)
    regData = fn.doRegion(maskSchema, regSc, option['dictReg'])
    ws = wb.sheets['compare ' + maskWs]
    fillData(regData, ws, 1, 3)


def fillProc(option, wb):
    """сбор данных о процедурах обработки шаблонов"""
    devSc = getProc(option['tbl'])
    devData = fn.doRegion('postproc_ru_9_99', devSc, dictDev)
    maskWs = 'proc'
    ws = wb.sheets[maskWs]
    fillData(devData, ws, 1, 2)
    if not devData:
        log(
            f"Нет данных {maskWs} на DEV-контуре. Проверьте правильность маски таблицы: \"{option['tbl']}\".", logWarn)

    regSc = getProc(option['tbl'], False)
    regData = fn.doRegion('p4e_postprocmanager_ru_X_XX',
                          regSc, option['dictReg'])
    ws = wb.sheets['compare ' + maskWs]
    fillData(regData, ws, 1, 0)


def fillData(data, ws, corrRow=0, corrCol=0):
    """запись данных в xlsx для сравнения"""
    ws.range((1 + corrRow, 1 + corrCol)).value = data


def checkData(wb, fileName, onlyProc=False):
    """вывод скриптов для корректировки"""
    warnWs = ['compare tbl_cols', 'compare tbl_cons']
    for ws in wb.sheets:
        wsNm = ws.name
        header = headers.get(wsNm, None)
        if not header:
            continue

        usdRng = ws.used_range
        maxRow = usdRng.rows.count
        cntI = 0
        for rng in usdRng.rows(2):
            if rng.color == (255, 128, 128):
                if isinstance(header, str):
                    header = [header]
                adrs = rng.get_address()
                rngData = ws.range(f'{adrs}:{adrs.split("$")[1]}{maxRow}')
                valArr = list(filter(bool, rngData.value))

                blnProc = wsNm == 'proc'
                if blnProc:
                    valArr = getAllProc(valArr, rngData.offset(0, 1), wsNm)
                elif onlyProc:
                    continue

                if wsNm == 'tables':
                    valArr = getAllTbl(valArr)

                if valArr:
                    if ((wsNm == 'tbl_cols' and cntI == 1) or (wsNm == 'tbl_cons' and cntI == 2) or wsNm in warnWs):
                        fileCur = logWarn
                    else:
                        fileCur = fileName

                    if not blnProc:
                        log('\n\n--' + header[cntI], fileCur)

                    log(valArr, fileCur)
                    log('commit;', fileCur)
                cntI += 1


def getAllTbl(arrOwner):
    """корректировка DDL витрин для вывода"""
    tblNew = list(map(lambda x: x.split(".")[1].lower().replace(
        " owner to sobr_tpldeveloper;", ""), arrOwner))
    if not tblNew:
        return

    arrNew = []
    for tbl in tblNew:
        tblDDL = fixTblDDL(tbl)
        if tblDDL:
            arrNew.append(tblDDL)
    return arrNew


def fixTblDDL(tbl):
    """корректировка DDL витрин"""
    txt = readFile('Schema.txt', enc='utf-8')
    start = f'CREATE TABLE {option["schema"]}.{tbl} ('
    end = getTblOwn(tbl, option['schema'], True, option['regCode'], '')[:-1]
    tblDDL = fixDDLReg(findTxt(txt, start, end, False))
    if tblDDL:
        tblDDL += ('\n' + getTblOwn(tbl,
                   option['schema'], False, option['regCode']) + ('\n'))
        tblDDL += (getSelectRight(tbl, option['schema'], False,
                   option['regCode'], 'analytic_ru_9_99') + ('\n' * 2))
    return tblDDL


def findTxt(txt, startPh, endPh, include=False):
    txtLow = txt.lower()
    startInd = txtLow.find(startPh.lower())
    endInd = txtLow.find(endPh.lower())
    if startInd == -1 or endInd == -1:
        return ''

    if (include):
        endInd += + len(endPh)
    return txt[startInd: endInd]


def getAllProc(arrOwner, rngProc, wsNm):
    """сбор процедур для полуения DDL"""
    new = list(map(lambda x: x.split(".")[1].lower().replace(
        " owner to sobr_tpldeveloper;", ""), arrOwner))
    allProc = list(filter(bool, rngProc.value))
    old = list(filter(lambda x: x not in new, allProc))

    arrAll = [fixProc(new, False), fixProc(old, True)]
    arrRes = []
    for i, procs in enumerate(arrAll):
        if procs:
            arrRes += ['\n\n--' + headers[wsNm][i]] + procs
    return arrRes


def fixProc(arrProc, checkMode=False, checkProc=[]):
    """корректировка DDL процедур для вывода"""
    arrNew = []
    regCode = option['regCode']
    for proc in arrProc:
        if checkProc and proc not in checkProc:
            continue
        procDDL = fn.doRegion('postproc_ru_9_99', getProcDDL(proc), dictDev)
        if len(procDDL) > 1:
            log(
                f'При создании DDL процедуры было получено больше 1 значения: {proc} ({devCode})', logWarn)
            continue
        else:
            procDDL = fixDDLReg(procDDL[0][0])

        if checkMode:
            procDDLReg = fn.doRegion('p4e_postprocmanager_ru_X_XX', getProcDDL(
                proc, False), option['dictReg'])
            if len(procDDLReg) > 1:
                log(
                    f"При создании DDL процедуры было получено больше 1 значения: {proc} ({regCode})", logWarn)
                continue
            else:
                procDDLReg = procDDLReg[0][0]

            if (fixProcDDL(procDDLReg) == fixProcDDL(procDDL)):
                continue
            # else:
            #     log(procDDLReg, proc + '_' +
            #         list(option['dictReg'].values())[0] + ' .txt')

        if procDDL:
            cngOwner = getProcOwn(proc, False, regCode)
            arrNew.append(procDDL + (';\n' + cngOwner + ('\n' * 2)))
    return arrNew


def fixProcDDL(proc):
    """корректировка DDL процедур для сравнения"""
    proc = fixEmptyChr(proc)
    param = proc[proc.index('('): proc.index(')') + 1]
    paramNew = param.replace('(IN ', '(').replace(', IN ', ', ')
    # удалять ли пробелы?
    return proc.replace(param, paramNew, 1).replace(' ', '')


def fixDDLReg(valDDL):
    """корректировка DDL под конкретный регион"""
    for keySch, valSch in list(schemasRep.items()):
        valDDL = valDDL.replace(keySch, valSch)
    for maskReg in ['X_XX', devCode]:
        valDDL = valDDL.replace(maskReg,  option['regCode'])
    return valDDL


appF = App(__main__, __main__)
appF.mainloop()
