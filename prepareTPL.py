from config import *

import xlwings as xw
from vbaScripts import *

from psgDB.scripts import *
import psgDB.func as fn
import time
from modService import *
import os
import sys
import re

from difflib import SequenceMatcher

# import tkinter as tk
from tkinter import filedialog

# Подготвока книги xlsx
class WB():
    def __init__(self):
        """Initializes the class object."""
        # self.fNm = filedialog.askopenfilename(title="Выберите файл ТЗ")
        self.app = xw.App(visible=True)
        self.app.screen_updating = False
        self.app.calculation = "manual"
        self.app.enable_events = False
        self.app.display_alerts = False

        tpl = filedialog.askopenfilename(title="Выберите файл TPL")
        if not tpl:
            return
        self.wb = self.app.books.open(tpl)

        for ws in self.wb.sheets:
            ws.used_range.api.WrapText = True

        # файлы и папки
        self.fileConfig = 'config.js'
        self.direct = self.getDirMain()

        # добавляем нужные скрипты
        module = self.wb.api.VBProject.VBComponents.Add(1)
        scripts = "".join([setStandard, formWB, formWS, formTbl,
                          custListWs, service, checked])
        module.CodeModule.AddFromString(scripts)

        # подтягиваем данные из БД
        self.dataConfig = self.getDataConfig()

        # формируем коллекцию пользовательских листов
        self.arrWs = self.wb.macro('getWS')(self.wb)
        self.wss = []
        self.hasWarnings = False
        for wsNm in self.arrWs:
            if wsNm == "Warnings":
                self.hasWarnings = True
            elif wsNm not in ["Информация", "Инструкция", "Warnings", "Комментарии"]:
                self.wss.append(WS(wsNm, self))

        # формируем конфиг книги
        self.config = self.getConfig()
        if not self.checkConfig():
            log("Конфиг не уникален")

        warn = Warnings(self)

    def getDirMain(self):
        if getattr(sys, 'frozen', False):
            return os.path.dirname(sys.executable)
        elif __file__:
            return os.path.dirname(__file__)

    # def toStandard(self):
    #     for ws in self.wss:
    #         self.wb.macro('setStandard')(ws.ws)

    def getDataConfig(self):
        """получение эталона конфига из БД"""
        script = getTblConfig()
        return sorted(fn.doRegion('ws_xls', script, dictDev),
                      key=lambda x: len(x[1]), reverse=True)

    def getConfig(self):
        """получение конфига шаблона"""
        res = []
        for ws in self.wss:
            res.append([ws.ws.name, ws.codeNm])
        return res

    def checkConfig(self):
        """проверка уникальность коднеймов конфига"""
        return len(self.config) == len(set([row[1] for row in self.config]))

    def writeConfig(self):
        modWs = ["Информация", "Настройка",
                 "Инструкция", "Титульный", "Список листов"]
        config = 'const templateConfig = [\n\t'
        for row in self.config:
            wsConfig = f"sheetName: '{row[0]}', codeName: '{row[1]}'"
            if row[0] in modWs:
                wsConfig += f', moduleName: {row[1][2:]}'
            config += '{' + wsConfig + '},\n\t'
        config += "];\n\nexport { templateConfig };"

        deleteFile(self.direct, [self.fileConfig])
        log(config, self.fileConfig)

    # def setNames(self):
    #     for ws in self.wss:
    #         ws.setNames()

    def __del__(self):
        """Automatically called when the object is destroyed."""
        for ws in self.wss:
            del ws
        self.app.screen_updating = True
        self.app.calculation = "automatic"
        self.app.enable_events = True
        self.app.display_alerts = True

        self.wb.save()
        self.wb.close()
        self.app.quit()


class WS():
    mskWsReg = r"-вр$"
    mskWsPops = r"\bнаселен.*\b"
    mskWsPlan = r"\bплан\b"
    mskWsOther = r"\bпрочи.\b"

    def __init__(self, wsNm, WB):
        # self.fNm = filedialog.askopenfilename(title="Выберите файл ТЗ")
        self.WB = WB
        self.ws = WB.wb.sheets(wsNm)

        self.charNm = {}
        self.codeNm = self.findCodeNm()
        self.nums = []

        # сдвиг таблицы, флаги видимости, размеры строк/столбцов, сокращение usedRange
        wb = self.WB.wb
        wb.macro('ReduceUsedRange')(self.ws)
        wb.macro('setStandard')(self.ws)

        # сбор диапазонов таблиц и динамик, расставление имен
        self.tables = self.getTables()
        self.adds = self.getAdds()
        self.dels = self.getDels()
        self.dyns = self.findDyn()

        # корректировка шрифтов и проверок
        # wb.macro('setFont')(self.ws)
        # wb.macro('clearValidation')(self.ws)
        # wb.macro('clearComments')(self.ws)
        # wb.macro('clearValue')(self.ws)

        self.setNames()
        self.corrTbls()

        if self.ws.name == 'Список листов':
            wb.macro("setColsListWs")(self.ws)

        print(self.ws.name + " обработан(" + self.codeNm + ")")

    def findCodeNm(self):
        """поиск конфига для конкретного листа"""
        # прямой поиск
        dataConfig = self.WB.dataConfig
        for row in [list(row) for row in dataConfig]:
            if row[1].lower() == self.ws.name.lower():
                return self.corrCodeNm(row[2])

        # поиск по основной части названия
        wsNmCor = self.wsNmToCheck()
        lenWs = int(len(wsNmCor)/2)
        data = [list(row) for row in dataConfig if len(row[1]) >= lenWs]
        for row in data:
            if re.search(r"\b.*{}.*\b".format(re.escape(self.corWsNm(row[1]))), wsNmCor, re.IGNORECASE):
                return self.corrCodeNm(row[2])

        # поиск по частичному совпадению названия
        for row in data:
            matcher = SequenceMatcher(None, wsNmCor, row[1].lower())
            row.append(matcher.ratio())
        row = max(data, key=lambda row: row[3])
        codeNm = ""
        if row[3] > 0.5:
            codeNm = self.corrCodeNm(row[2])
        return codeNm

    def corrCodeNm(self, code):
        """корректировка коднейма и модуля"""
        corrs = [('pops', '_Pops'), ('other', '_Other'),
                 ('plan', '_P'), ('regCopyWs', '_VR')]
        charNm = self.charNm
        for cor in corrs:
            if cor[0] in charNm and charNm[cor[0]]:
                code += cor[1]
        return code

    def wsNmToCheck(self):
        """преобразование названия листа для проверки совпадения"""
        wsNm = self.ws.name
        replacer = [('regCopyWs', self.mskWsReg), ('other', self.mskWsOther),
                    ('pops', self.mskWsPops), ('plan', self.mskWsPlan)]
        for rep in replacer:
            self.charNm[rep[0]] = bool(re.search(rep[1], wsNm, re.IGNORECASE))
            wsNm = re.sub(rep[1], "", wsNm, 1, re.IGNORECASE)
        return self.corWsNm(wsNm)

    def corWsNm(self, wsNm):
        """стандатрное преобразование названия листа"""
        return wsNm.lower().replace('(', '').replace(')', '').strip()

    def getTables(self):
        """стандатрное преобразование названия листа"""
        return self.WB.wb.macro("getTables")(self.ws)

    def getAdds(self):
        """получение кнопок добавить"""
        adds = self.WB.wb.macro("getAdds")(self.ws)
        if not adds:
            return
        addsArr = []
        for add in adds:
            rng = self.ws.range(add)
            rowAdd = not rng.rows.count > 1
            addsArr.append(dict(row=rng.row, col=rng.column,
                           rowAdd=rowAdd, address=add))
        # ToDo: сделать проверку - если несколько кнпоок в одной строке, то динамики столбцовые
        arrCols = list(set([add['col'] for add in addsArr]))
        arrCols.sort()
        for i, col in enumerate(arrCols):
            self.ws.cells(1, col).value = f"adds_{i + 1}"
        for add in addsArr:
            add['level'] = arrCols.index(add['col'])
        return addsArr

    def getDels(self):
        """получение кнопок удалить"""
        dels = self.WB.wb.macro("getDels")(self.ws)
        if not dels:
            return
        delsArr = []
        for dlt in dels:
            rng = self.ws.range(dlt)
            delsArr.append(dict(row=rng.row, col=rng.column, address=dlt))

        arrCols = list(set([dlt['col'] for dlt in delsArr]))
        arrCols.sort()
        for i, col in enumerate(arrCols):
            self.ws.cells(1, col).value = f"dels_{i + 1}"
        return delsArr

    def findDyn(self):
        """получение кнопок удалить"""
        # динамики
        if (self.adds):
            # уровни
            lvls = list(set([add['level'] for add in self.adds]))
            lvls.sort()

            arrDyn = []
            for lvl in lvls:
                arrDyn.append(self.getRngDyn(lvl))
            return arrDyn

    def getRngDyn(self, lvl):
        """возвращает массив диапазонов динамик указанного уровня"""
        addsToName = list(
            filter(lambda add: add['level'] == lvl, self.adds))
        addsToName.sort(key=lambda add: add['row'])
        # colAds = addsToName[0]['col']

        colDels = self.WB.wb.macro("getCol")(self.ws, f'dels_{lvl + 1}')
        delsToName = list(
            filter(lambda dlt:  dlt['col'] == colDels, self.dels))
        delsToName.sort(key=lambda dlt: dlt['row'])

        arrRng = []
        for add in addsToName:
            rowAds = add['row']
            dels = list(
                filter(lambda dlt: dlt['row'] < rowAds, delsToName))

            startRng = self.ws.cells(
                min(dels, key=lambda x: x['row'])['row'], add['col'])
            endRng = self.ws.range(add['address'])
            arrRng.append(self.ws.range(startRng, endRng))

            delsToName = list(
                filter(lambda dlt: dlt not in dels, delsToName))
        return arrRng

    def getRngEnd(self):
        usdRng = self.ws.used_range
        rowEnd = usdRng.row + usdRng.rows.count - 1
        colEnd = usdRng.column + usdRng.columns.count - 1
        return self.ws.cells(rowEnd, colEnd)

    def setNames(self):
        """присвоение имён диапазонам и столбцам"""
        code = self.codeNm
        self.ws.range('AA20').name = f"flag_start_{code}"

        colAds = None
        if (self.dyns):
            # столбцы нумерации
            nums = self.WB.wb.macro('getNums')(self.ws)
            if nums:
                self.nums = list(set(nums))
                self.nums.sort()
            for i, col in enumerate(self.nums):
                self.ws.cells(1, col).value = f"nums_{i + 1}"

            for lvl, dyns in enumerate(self.dyns):
                # блоки динамик
                nmCol = f"block_{lvl + 1}"
                colBlocks = self.WB.wb.macro("getCol")(
                    self.ws, nmCol)
                if not colBlocks:
                    colBlocks = self.getRngEnd().column + 1 + lvl
                self.ws.cells(1, colBlocks).value = nmCol
                self.ws.cells(4, colBlocks).value = 0

                # TODO: проверка уникальности
                # dyns[0].column

                # диапазоны динамик первого уровня
                for i, rng in enumerate(dyns):
                    if lvl == 0:
                        colAds = dyns[0].column
                        rng.name = f'ADD_{i + 1}_{code}'
                        if (self.nums):
                            self.WB.wb.macro('corrVisDyn')(rng, self.nums[0])
                    self.ws.cells(rng.row, colBlocks).value = 'et'
                    # rngBlock = rng.offset(0, colBlocks - rng.column)
                    # if not rngBlock.merge_cells:
                    #     rngBlock.merge()
                # self.WB.wb.macro("moveBlocks")(self.ws, colBlocks)

        # метки таблиц
        if (colAds):
            colStartTblData = colAds + 1
        else:
            colStartTblData = None
        for i, tbl in enumerate(self.tables):
            rngTbl = self.ws.range(tbl)
            if not colStartTblData:
                colStartTblData = rngTbl.column
            self.WB.wb.macro('setTblNames')(
                rngTbl, code, i + 1, colStartTblData)

        # конец листа
        rngEnd = self.getRngEnd()
        if rngEnd.value != 'end':
            rngEnd = rngEnd.offset(1, 1)
        rngEnd.value = 'end'
        rngEnd.name = f"flag_end_{code}"
        self.ws.cells(4, rngEnd.column).value = 0
        self.ws.cells(rngEnd.row, 4).value = 0

    def corrTbls(self):
        """корректировка флагов видимости в таблицах"""
        wb = self.WB.wb
        if 'regCopyWs' in self.charNm and self.charNm['regCopyWs']:
            for tbl in self.tables:
                wb.macro('setRegFormulas')(self.ws.range(tbl))


class Warnings():
    def __init__(self, WB):
        self.warnings = []
        self.WB = WB
        self.wb = WB.wb
        self.counter = 0
        if not WB.hasWarnings:
            self.ws = self.wb.sheets.add()
            self.ws.name = "Warnings"
            self.ws.range(1, 1).value = ["Описание", "Лист", "Ячейка"]
            self.ws.range(1, 1).column_width = 100
            self.ws.range(1, 2).column_width = 25
            self.ws.range(1, 3).column_width = 15
            self.ws.range('A1:C1').api.HorizontalAlignment = -4108
            self.ws.range('A1:C1').api.VerticalAlignment = -4108
        else:
            self.ws = self.wb.sheets["Warnings"]
            self.wb.macro('clearCheck')(self.ws)

        # проверки
        if not self.wb.names("ORG_ID"):
            self.addWarnings("Не найден диапазон ORG_ID")
        self.check('checkLocked', 'Заблокирована ячейка пользователя')
        self.check('checkUnLocked', 'Разблокирована техническая ячейка')
        self.ws.range('A2').value = self.warnings

    def check(self, checkProc, msg):
        """проверка ячеек листов по имени процедуры"""
        for wsNm in self.WB.arrWs:
            if wsNm == "Warnings":
                continue
            wsCheck = self.wb.sheets(wsNm)
            arrCheck = self.wb.macro(checkProc)(wsCheck)
            if arrCheck:
                for adrRng in arrCheck:
                    self.addWarnings(msg, adrRng)

    def addWarnings(self, msg, rng=None):
        """добавление предупреждений"""
        self.warnings.append((msg, rng))
        self.counter += 1


# start_time = time.time()
# tpl = WB()
# # tpl.toStandard()
# tpl.writeConfig()
# del tpl
# print(time.time() - start_time)
