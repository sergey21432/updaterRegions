from orcDB.func import getRegCode
from psgDB.func import getRegPPM, getSchemasTpl

dictReg = getRegCode()

regPPM = getRegPPM('p4e_postprocmanager_ru_X_XX', dictReg)
shmasTpl = getSchemasTpl()

devCode = '9_99'
dictDev = {devCode: 'DEV'}
headers = {
    'index_forms': 'МЕТАОПИСАНИЕ. Отсутствуют записи в tm_index_forms:',

    'logical & physical': ['МЕТАОПИСАНИЕ. Отсутствуют записи в tm_logical_indexes:', 'МЕТАОПИСАНИЕ. Отсутствуют записи в tm_physical_indexes:'],

    'templates': ['PPM. Отсутствуют записи о шаблонах в Templates:', 'PPM. Отсутствуют записи об обработке шаблонов в TemplateOptions:',
                  'PPM. Неверная запись о процедурах обработки шаблонов в TemplateOptions:'],

    'template_files': 'PPM. Не обновлены киперы для шаблонов:',

    'tables': ['ВИТРИНЫ. Отсутствуют следующие витрины:'],

    'tbl_cols': ['ВИТРИНЫ. Отсутствуют следующие столбцы:', 'ВИТРИНЫ. Следующие столбцы витрин имеют неверный тип данных:',
                 'ВИТРИНЫ. Следующие столбцы витрин имеют неверные комментарии:'],

    'compare tbl_cols': 'ВИТРИНЫ. Найдены лишние столбцы, отсутствующие на DEV:',

    'tbl_cons': ['КЛЮЧИ. Отсутствуют следующие ключи уникальности',
                 'КЛЮЧИ. Следующие ключи уникальности требуют доработки по составляющим их полям:',
                 'КЛЮЧИ. Следующие ключи уникальности требуют доработки вурчную, так как часть полей были удалены из ключа:',],

    'compare tbl_cons': 'ВИТРИНЫ. Найдены лишние ключи уникальности, отсутствующие на DEV:',

    'proc': ['ПРОЦЕДУРЫ. Отсутствуют следующие процедуры:', 'ПРОЦЕДУРЫ. Найдены отличия в следующих процедурах:']
}

schemasRep = {
    'postproc_ru_9_99': 'p4e_postprocmanager_ru_X_XX',
    'eas_ru_9_99': 'eas_data_ru_X_XX',
}

# emptyChr = ['\r', '\n']
