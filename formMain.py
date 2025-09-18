from tkinter import *
from tkinter import ttk
from config import regPPM, shmasTpl
import tkinter as tk
import tkinter.messagebox as mb
from prepareTPL import WB
import time


class App(tk.Tk):
    def __init__(self, fnc_check_infra, fnc_get_update):
        super().__init__()

        self.fnc_check_infra = fnc_check_infra
        self.fnc_get_update = fnc_get_update
        self.getMainMenu()

    def getMainMenu(self):
        self.clear_grid()
        self.title('Выберите действие:')
        self.geometry("900x200")

        btn_infra = self. get_btn('Сравнение инфры', self.do_check_infra)
        btn_infra.grid(row=1, column=1)

        btn_update = self. get_btn('Обновление по ТЗ', self.get_update)
        btn_update.grid(row=1, column=2)

        btn_update = self. get_btn(
            'Подготовка TPL по стандартам', self.get_Standard)
        btn_update.grid(row=1, column=3)

    def clear_grid(self):
        for widget in self.grid_slaves():
            widget.grid_forget()

    def get_btn(self, txt, cmd):
        return Button(self, text=txt,
                      padx=10, pady=10, command=cmd)

    def get_update(self):
        self.clear_grid()
        self.title('Получение скрипта обновления по ТЗ')
        self.get_btn('Для Excel', self.fnc_get_update)
        self.get_btn('Для Web', self.fnc_get_update)

    def get_Standard(self):
        self.clear_grid()
        self.title('Изменение tpl по стандартам')
        start_time = time.time()
        wb = WB()
        wb.writeConfig()
        wb.__del__
        del wb
        print(time.time() - start_time)
        # del self
        self.destroy()

    def do_check_infra(self):
        self.clear_grid()

        self.title('Запрос данных для сравнения инфры')
        # self.geometry("900x200")

        self.lblForm = Label(
            self, text='Введите маску шаблона для сверки инфры, например: ENERGY.CALC.NVV.TSO%. Важен регистр.', justify=RIGHT)
        self.inpBx = Entry(self, width=30)
        self.lblForm.grid(row=1, column=1)
        self.inpBx.grid(row=1, column=2)

        self.lblReg = Label(
            self, text='Выберите регион для сравнения или все регионы', justify=RIGHT)
        self.cbx = ttk.Combobox(values=sorted(
            list(regPPM.values())), width=28, state="readonly")
        self.lblReg.grid(row=3, column=1)
        self.cbx.grid(row=3, column=2)

        self.valRegAll = tk.IntVar()
        self.chbRegAll = tk.Checkbutton(
            self, text="Выбрать все регионы", variable=self.valRegAll, command=self.chbClick)
        self.chbRegAll.grid(row=4, column=2)

        self.lblTbl = Label(
            self, text='Введите маску витрины для сверки инфры, например: ee_calc_nvv_eias_%', justify=RIGHT)
        self.inpBxTbl = Entry(self, width=30)
        self.lblTbl.grid(row=5, column=1)
        self.inpBxTbl.grid(row=5, column=2)

        lblSchema = Label(
            self, text='Выберите схему с витринами для сверки инфры', justify=RIGHT)
        cbxSchema = ttk.Combobox(values=sorted(
            shmasTpl), width=28, state="readonly")
        lblSchema.grid(row=7, column=1)
        cbxSchema.grid(row=7, column=2)
        self.lblSchema = lblSchema
        self.cbxSchema = cbxSchema

        self.valExecute = tk.IntVar()
        self.chbExecute = tk.Checkbutton(
            self, text="Выполнить скрипт", variable=self.valExecute)
        self.chbExecute.grid(row=8, column=2)

        btn = Button(self, text='Выполнить',
                     padx=10, pady=10, command=self.enter)
        btn.grid(row=9, column=2)
        self.btn = btn

        self.lblRes = Label(self, text='Выполняем сравнение', justify=CENTER)
        self.fNm = None
        self.descr = None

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
            self.option = {'maskForm': maskTpl, 'regName': reg, 'regPPM': regPPM, 'tbl': prxTbl, 'schema': schema,
                           'regs': regs, 'execScript': self.valExecute.get()}
            self.after(0, self.fnc_check_infra)
            # self.destroy()

    def endReg(self, fNm):
        self.fNm = fNm
        msg = f"Сравнение инфры прошло успешно. Скрипты сохранены в файле {self.fNm}"
        mb.showinfo("Успешно", msg)
        self.lblRes.grid_forget()
        self.btn.configure(state="normal")

    def endMsg(self):
        msg = f"Работа приложения закончена."
        mb.showinfo("Успешно", msg)

    def errorMsg(self, descr):
        self.descr = descr
        msg = f"Критическая ошибка. {self.descr}"
        mb.showerror("Ошибка", msg)

    def chbClick(self):
        if self.valRegAll.get() == 1:
            self.cbx.configure(state="disabled")
            self.cbx.set("")
        else:
            self.cbx.configure(state="readonly")
