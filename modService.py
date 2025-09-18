import os


def fixEmptyChr(val):
    """удаляет из строк переносы строк"""
    if isinstance(val, str):
        for chr in ['\r', '\n']:
            val = val.replace(chr, '')
    return val


def log(message, fileName='logMain.txt'):
    """логирование действий"""
    with open(fileName, "a", encoding="utf-16") as text_file:
        if isinstance(message, str):
            text_file.write(message + '\n')
        else:
            for msg in message:
                text_file.write(msg + ['\n' if msg != '\n' else ''][0])


def deleteFile(dirM, fileName):
    """удаление файла"""
    if isinstance(fileName, str):
        fileName = [fileName]

    for file in fileName:
        if os.path.isfile(file):
            os.remove(os.path.join(dirM, file))


def readFile(file, enc='utf-16'):
    """
    Читает содержимое файла и возвращает его в виде строки.
    Параметры: file (str): Путь к файлу, который нужно прочитать.
    Возвращает: str: Содержимое файла в виде строки.
    """
    with open(file, "r", encoding=enc) as fileR:
        return fileR.read()
