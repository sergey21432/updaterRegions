from contextlib import closing
import cx_Oracle
import os
import sys
import tkinter as tk
from tkinter import filedialog

if getattr(sys, 'frozen', False):
    dirM = os.path.dirname(sys.executable)
elif __file__:
    dirM = os.path.dirname(__file__)

dir_Orc = dirM + '\instantclient_21_10'

cx_Oracle.init_oracle_client(
    lib_dir=dir_Orc)


def log(message, fileName='log.txt'):
    """логирование действий"""
    with open(fileName, "a", encoding="utf-16") as text_file:
        if isinstance(message, str):
            text_file.write(message + '\n')
        else:
            for msg in message:
                text_file.write(msg + '\n')


def getConn(user='', password=''):
    """функция для получения коннекта к БД"""
    return cx_Oracle.connect(user=user, password=password,
                             dsn="")


def getRegCode():
    """получение кодов регионов из БД oracle"""
    sql = 'select reg.region_name, replace(reg.code, \'RU.\') from FST_RST_REGION_FULL reg'
    with closing(getConn()) as conn:
        with conn.cursor() as cursor:
            cursor.execute(sql)
            records = cursor.fetchall()

            regCode = {}
            for row in records:
                if isinstance(row[1], str):
                    regCode[row[1].replace('.', '_')] = row[0]
            return regCode


def doReq(conn, req, changeDB=False, cbFunc=None, regCode='', idTB=0):
    """исполнение запроса"""
    with conn.cursor() as cursor:
        log(req)
        cursor.execute(req)
