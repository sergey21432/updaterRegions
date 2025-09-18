from tkinter import *
from tkinter import ttk, filedialog
from config import regPPM, shmasTpl
import tkinter as tk
import tkinter.messagebox as mb


class Form(tk.Tk):
    def __init__(self, main, fUpd):
        super().__init__()
        self.main = main
        self.fUpd = fUpd
        self.descr = None

        self.title('Выбор варианта update:')
        self.geometry("900x200")

        self.lblType = Label(
            self, text='Выберите для какого типа шаблноа писать патч:', justify=RIGHT)
        self.lblType.grid(row=1, column=1)
        self.cbxType = ttk.Combobox(
            values=['Excel', 'EIAS'], width=28, state="readonly")
        self.cbxType.grid(row=1, column=2)

        btn = Button(self, text='Написать основу для патча',
                     padx=10, pady=10, command=self.enter)
        btn.grid(row=2, column=2)
        self.btn = btn

        self.lblRes = Label(self, text='Пишем патч', justify=CENTER)
        self.fNm = filedialog.askopenfilename(title="Выберите файл ТЗ")

    def enter(self):
        maskTpl = self.inpBx.get()
        reg = self.cbx.get()
        if self.valRegAll.get() == 1:
            regs = regPPM
        else:
            regs = {k: v for k, v in regPPM.items() if v == reg}

        prxTbl = self.inpBxTbl.get().lower()
        schema = self.cbxSchema.get()
        self.btn.configure(state="disabled")
        self.lblRes.grid(row=10, column=2)

        if len(maskTpl) != 0 and len(regs) != 0 and len(prxTbl) != 0 and len(schema) != 0:
            self.option = {'maskForm': maskTpl, 'regName': reg,
                           'regPPM': regPPM, 'tbl': prxTbl, 'schema': schema, 'regs': regs}
            self.after(0, self.main)
            # self.destroy()

    def endReg(self):
        msg = f"Патч сохранен в файле {self.fUpd}"
        mb.showinfo("Успешно", msg)

    def endMsg(self):
        msg = f"Работа приложения закончена."
        mb.showinfo("Успешно", msg)
        self.destroy()

    def errorMsg(self, descr):
        self.descr = descr
        msg = f"Критическая ошибка. {self.descr}"
        mb.showerror("Ошибка", msg)
        self.destroy()
