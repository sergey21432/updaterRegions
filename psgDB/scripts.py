def isSchemaExists(nameSchema):
    """проверка существования схемы"""
    return f'SELECT EXISTS(SELECT 1 FROM pg_namespace WHERE nspname = \'{nameSchema}\');'


def joinSqlLst(lst, start='(\'', end='\')', sep='\', \''):
    """преобразование списка в строку"""
    return f'{start}' + sep.join(lst) + f'{end}'


def getTS(minutes=0):
    """получение времени"""
    return f'select now() - interval \'{minutes} minutes\''


def getIndxForm(maskForm, dev=True):
    """получение данных из Index Forms"""
    cols = ['Code']
    if dev:
        cols.extend(['Name', 'Namespace'])
        schema = 'eas_ru_9_99'
    else:
        schema = 'eas_data_ru_X_XX'

    sqlCols = joinSqlLst(cols, start='x."', end='"', sep='", x."')
    return f'SELECT {sqlCols} from {schema}.tm_index_forms x where (x."Code" like \'{maskForm}\') order by x."Code";'


def getLPIndex(maskForm, dev=True):
    """получение данных из logical и physical index"""
    if dev:
        schema = 'eas_ru_9_99'
    else:
        schema = 'eas_data_ru_X_XX'

    return 'SELECT x."Code" as if_code, li."Code" as li_code, li."Name" as li_name, tpi."Code" as pi_Code, tpi."Name" as pi_name, tpi."UnitId" as pi_ui ' + \
        f'from {schema}.tm_index_forms x join {schema}.tm_logical_indexes li on li."IndexFormId" = x."Id" join {schema} .tm_physical_indexes tpi on ' + \
        f'tpi."LogicalIndexId" = li."Id" where (x."Code" like \'{maskForm}\') order by x."Code";'


def getTemplates(maskForm, dev=True):
    """получение данных из templates"""
    if dev:
        schema = 'postproc_ru_9_99'
    else:
        schema = 'p4e_postprocmanager_ru_X_XX'

    return f'SELECT x1."Code" as t_code, x2."TemplateId", x1."Active", x1."PathId", x2."Value", x2."Type" from {schema}."Templates" x1 left join ' + \
        f'{schema}."TemplateOptions" x2 on x1."Id" = x2."TemplateId" where (x1."Code" like \'{maskForm}\');'


def getTmplFiles(maskForm, dev=True):
    """получение данных из template_files"""
    if dev:
        schema = 'postproc_ru_9_99'
    else:
        schema = 'p4e_postprocmanager_ru_X_XX'

    return f'SELECT x1."Code" as t_code, x."Guid", x."Name", x."Type" from {schema}."Templates" x1 left join ' + \
        f'{schema}."TemplateFiles" x on x."TemplateId" = x1."Id" where (x1."Code" like \'{maskForm}\');'


def getTbls(tblMask, schema, dev=True):
    """получение списка витрин"""
    return f'SELECT ptb.tablename, ptb.schemaname from pg_catalog.pg_tables ptb where (ptb.tablename like \'{tblMask}\' and ptb.schemaname like \'{schema}\');'


def getSchemas():
    """получение списка схем с данными шаблонов"""
    return 'select schema_name from information_schema.schemata s where s.schema_name like \'%_data_%_9_99\';'


def getCols(tblMask, schema, dev=True):
    """получение описания столбцов витрин"""
    return 'select table_schema, table_name, column_name, udt_name, character_maximum_length, numeric_precision, ' +\
        'numeric_scale, pgd.description from pg_catalog.pg_statio_all_tables as st inner join information_schema.columns c ' +\
        'on (c.table_schema = st.schemaname and c.table_name = st.relname) left join pg_catalog.pg_description pgd on ' +\
        '(pgd.objoid = st.relid and pgd.objsubid = c.ordinal_position) ' +\
        f' where c.table_schema = \'{schema}\' and c.table_name like \'{tblMask}\';'


def getCons(tblMask, schema, dev=True):
    """получение описания ключей уникальности витрин"""
    return 'SELECT nsp.nspname, rel.relname, con.conname, pg_catalog.pg_get_constraintdef(con.oid, true) as condef ' +\
        'FROM pg_catalog.pg_constraint con INNER JOIN pg_catalog.pg_class rel ON rel.oid = con.conrelid ' +\
        'INNER JOIN pg_catalog.pg_namespace nsp ON nsp.oid = connamespace ' +\
        f"WHERE nsp.nspname = '{schema}' AND rel.relname like '{tblMask}' And con.contype = 'u' ORDER BY 1;"


def getProc(tblMask, dev=True):
    """получение списка процедур"""
    if dev:
        schema = 'postproc_ru_9_99'
    else:
        schema = 'p4e_postprocmanager_ru_X_XX'

    return 'SELECT distinct routines.routine_name FROM information_schema.routines LEFT JOIN information_schema.parameters ON ' +\
        f'routines.specific_name=parameters.specific_name WHERE (routines.specific_schema=\'{schema}\' and (routines.routine_name like \'{tblMask}\'))' +\
        'ORDER BY routines.routine_name;'


def getProcDDL(procName, dev=True):
    """получение DDL процедуры"""
    if dev:
        schema = 'postproc_ru_9_99'
    else:
        schema = 'p4e_postprocmanager_ru_X_XX'

    return 'SELECT pg_get_functiondef((select pc.oid FROM pg_proc pc left join pg_namespace nsc on pc.pronamespace = nsc.oid where ' +\
        f'proname = \'{procName}\' and nsc.nspname = \'{schema}\'));'


def getProcOwn(procName, dev=True, regCode=None):
    """передача прав на процедуры"""
    if dev:
        schema = 'postproc_ru_9_99'
    else:
        schema = 'p4e_postprocmanager_ru_X_XX'
        if regCode:
            schema = schema.replace('X_XX', regCode)

    return f"ALTER PROCEDURE {schema}.{procName} OWNER TO sobr_tpldeveloper;"


def getTblOwn(tblName, schema, dev=True, regCode=None, owner='sobr_tpldeveloper'):
    """передача прав на таблицы"""
    if not dev:
        if regCode:
            schema = schema.replace('9_99', regCode)
        else:
            schema = schema.replace('9_99', 'X_XX')
    return f"ALTER TABLE {schema}.{tblName} OWNER TO {owner};"


def getSelectRight(tblName, schema, dev=True, regCode=None, owner='sobr_tpldeveloper'):
    sql = f"GRANT SELECT ON TABLE {schema}.{tblName} TO {owner};"
    if not dev:
        if regCode:
            sql = sql.replace('9_99', regCode)
        else:
            sql = sql.replace('9_99', 'X_XX')
    return sql


def getTblConfig():
    """получение данных из о стандартных коднеймах и названиях модулей"""
    return f'SELECT * from ws_xls.tpl_configs;'
