import psycopg2 as psc
from .configDB import *
from contextlib import closing
from .scripts import *
from datetime import datetime as dt


def getConn(ip=hostProd, login=logDef):
    """функция для получения коннекта к БД"""
    if not login:
        login = logDef
    passw = dictPass.get(login, passDef)

    if (ip == 'x.x.x.x'):
        portDB = 2345
    elif (ip == 'y.y.y.y'):
        portDB = 25432
    else:
        portDB = 5432

    return psc.connect(dbname='postgres', user=login,
                       password=passw, host=ip, port=portDB)


def getRegHost(regCode):
    """получение хоста по коду региона"""
    return dictHost.get(regCode, hostProd)


def log(message, fileName='logPostgre.txt'):
    """логирование действий"""
    with open(fileName, "a", encoding="utf-16") as text_file:
        if isinstance(message, str):
            text_file.write(message + '\n')
        else:
            for msg in message:
                text_file.write(msg + '\n')

    # changeDB:
    # True - изменение данных БД
#     # False - получения данных из БД


def doRegion(schemaMask, reqSQL, dictReg, changeDB=False, cbFunc=None):
    """тиражирование запроса по регионам"""
    for regCode in dict.keys(dictReg):
        schema = schemaMask.replace('X_XX', regCode)
        req = reqSQL.replace(schemaMask, schema)
        req = req.replace('X_XX', regCode)

        if regCode == '9_99':
            login = 'postgres'
        else:
            login = logDef

        # подключение и проверка
        try:
            with closing(getConn(getRegHost(regCode), login)) as conn:
                # проверка наличия схемы
                with conn.cursor() as cursor:
                    if schema:
                        try:
                            cursor.execute(isSchemaExists(schema))
                            blnExists = cursor.fetchall()
                            if not blnExists[0][0]:
                                print('Schema not found ' + schema + ' for ' +
                                      dictReg[regCode] + f'({regCode}).')
                                continue
                        except:
                            log('Error: schema' + schema + ' for ' +
                                dictReg[regCode] + f'({regCode}).')
                            continue

                # исполнение запроса
                try:
                    res = doReq(conn, req, changeDB, cbFunc, regCode)
                    log('Execution request for ' +
                        dictReg[regCode] + f'({regCode}).')
                    return res

                except:
                    log('Error: execution request for ' +
                        dictReg[regCode] + f'({regCode}).')
        except:
            log('Connection error: ' +
                dictReg[regCode] + f'({regCode}).')


def doReq(conn, req, changeDB=False, cbFunc=None, regCode=''):
    """исполнение запроса"""
    with conn.cursor() as cursor:
        log('Request: ' + req)
        cursor.execute(req)
        if changeDB:
            if cbFunc:
                records = cursor.fetchall()
                cbFunc(records, regCode, conn)
            else:
                conn.commit()
        else:
            records = cursor.fetchall()
            if cbFunc:
                cbFunc(records, regCode)
            else:
                return records


def getRegPPM(schemaMask, dictReg):
    """проверка наличия ppm по регионам"""
    regPPM = {}
    for regCode in dict.keys(dictReg):
        schema = schemaMask.replace('X_XX', regCode)
        login = logDef
        # подключение и проверка
        try:
            with closing(getConn(getRegHost(regCode), login)) as conn:
                # проверка наличия схемы
                with conn.cursor() as cursor:
                    try:
                        cursor.execute(isSchemaExists(schema))
                        blnExists = cursor.fetchall()
                        if blnExists[0][0]:
                            regPPM[regCode] = dictReg[regCode]
                            # log('Schema not found ' + schema + ' for ' +
                            #       dictReg[regCode] + f'({regCode}).')
                    except:
                        log('Error check schema' + schema + ' for ' +
                            dictReg[regCode] + f'({regCode}).')
        except:
            log('Connection error: ' +
                dictReg[regCode] + f'({regCode}).')
    return regPPM


def getSchemasTpl(dictReg={'9_99': 'DEV'}):
    """проверка наличия ppm по регионам"""
    req = getSchemas()
    for regCode in dict.keys(dictReg):
        if regCode == '9_99':
            login = 'postgres'
        else:
            login = logDef
        # подключение и проверка
        try:
            with closing(getConn(getRegHost(regCode), login)) as conn:
                # проверка наличия схемы
                with conn.cursor() as cursor:
                    try:
                        cursor.execute(req)
                        rec = cursor.fetchall()
                    except:
                        log('Error request' + ' for ' +
                            dictReg[regCode] + f'({regCode}).')
        except:
            log('Connection error: ' +
                dictReg[regCode] + f'({regCode}).')
    return [element for tuple in rec for element in tuple]


# def requestCheck(reqdev=True):
#     arrTpl = cgDB.dictTpl.get(sphere, None)
#     if arrTpl:
#         filterTpl = f' where UPPER (x."Code") LIKE ANY(ARRAY{sc.joinSqlLst(arrTpl, "[", "]")})'
#     else:
#         filterTpl = ''
#     requestSQL = f'SELECT x."Code", x."Name", x."Namespace" from {arrReplace[2][1]}.tm_index_forms x{filterTpl} order by x."Code";'

#     dictDf['9_99'] = pd.DataFrame(fnPsg.doReq(
#         conn=fnPsg.getConn('', 'postgres'), req=requestSQL),  columns=['code', 'name', 'namespace'])
#     dfDev = dictDf['9_99']
#     if (dfDev.empty):
#         return
#         # with pd.ExcelWriter('DEV' + '.xlsx') as writer:
#        #     dfDev.to_excel(writer)

#     schemaMask = arrReplace[2][0]
#     req = requestSQL.replace(arrReplace[2][1], schemaMask)
#     fnPsg.doRegion(schemaMask, req, dictReg={
#                    '2_52': 'Нижегородская область'}, cbFunc=doRegDf)
