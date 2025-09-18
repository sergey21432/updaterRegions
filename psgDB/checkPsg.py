import pandas as pd
import os
import config as cgDB
import psgDB.scripts as sc
import psgDB.func as fnPsg

hours = 300
dir_path = os.path.dirname(os.path.realpath(__file__))

procName = 'connect_ee_tech_load_mfo'

arrReplace = [
    ('p4e_postprocmanager_ru_9_99', 'postproc_ru_9_99'),
    'tpl_data_ee_ru_9_99',
    ('eas_data_ru_X_XX', 'eas_ru_9_99'),
    'p4e_connectionrates_ru_9_99_contextdata']

dictDf = {}


def requestCheck(sphere):
    arrTpl = cgDB.dictTpl.get(sphere, None)
    if arrTpl:
        filterTpl = f' where UPPER (x."Code") LIKE ANY(ARRAY{sc.joinSqlLst(arrTpl, "[", "]")})'
    else:
        filterTpl = ''
    requestSQL = f'SELECT x."Code", x."Name", x."Namespace" from {arrReplace[2][1]}.tm_index_forms x{filterTpl} order by x."Code";'

    dictDf['9_99'] = pd.DataFrame(fnPsg.doReq(
        conn=fnPsg.getConn('x.x.x.x', 'postgres'), req=requestSQL),  columns=['code', 'name', 'namespace'])
    dfDev = dictDf['9_99']
    if (dfDev.empty):
        return
        # with pd.ExcelWriter('DEV' + '.xlsx') as writer:
       #     dfDev.to_excel(writer)

    schemaMask = arrReplace[2][0]
    req = requestSQL.replace(arrReplace[2][1], schemaMask)
    fnPsg.doRegion(schemaMask, req, dictReg={'2_52': 'Нижегородская область'}, cbFunc=doRegDf)


def doRegDf(records, regCode, idTB=0):
    file = '{regCode}_check_indexForms_.txt'
    dfDev = dictDf['9_99']
    dfProd = pd.DataFrame(records,  columns=['code', 'name', 'namespace'])

    if (not dfProd.empty):
        compareIndxForms(dfDev, dfProd, file, arrReplace[2][0], regCode)
        compareIndxForms(dfProd, dfDev, file, arrReplace[2][1])


def compareIndxForms(dfEt, dfCheck, file, schemaMask, regCode='9_99'):
    msg = []
    for index, row in dfEt.iterrows():
        if not dfCheck['code'].isin([row['code']]).any():
            msg.append(f'INSERT INTO {schemaMask.replace("X_XX", regCode)}.tm_index_forms ' +
                       '("Guid", "Code", "Name", "Namespace", "AuditDate") VALUES ' +
                       f'(gen_random_uuid(), \'{row["code"]}\', \'{row["name"]}\', \'{row["namespace"]}\', now());')

    if len(msg) > 0:
        if regCode == '9_99':
            region = 'DEV'
        else:
            region = cgDB.dictReg[regCode]

        fnPsg.log(
            f'{region}, отсутствуют записи о шаблонах в tm_index_forms:', file)
        fnPsg.log(msg, file)
        fnPsg.log('\n', file)


requestCheck('ee')
