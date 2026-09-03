# Besme Allah Rahman Rahim

import os
import pprint
import time
from tkinter import *
from tkinter import ttk
from tkinter import filedialog as tkfd
from tkinter import messagebox as mbox

import numpy as np
from matplotlib import pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk
from docx import Document

import isothermal as iso
import kinetic as kin
from utilis import add_equation, add_parameters, rotate_paragraph, load


class App(Tk):
    bg = '#1199DD'

    def __init__(self):
        print("Besme Allah Rahman Rahim")
        print()
        super().__init__()
        self.title("Isothermal and cinetic models")
        self.geometry("1100x660")
        self.resizable(False, False)
        self.config(bg=self.bg)
        # make the necessary directories
        if not os.path.exists(r'save'):
            os.makedirs(r'save')

        self.date = time.strftime('%Y%m%d')
        if not os.path.exists(fr'save\{self.date}'):
            os.makedirs(fr'save\{self.date}')

        # Add tree *****************************************************************************************************
        self.tree_frame = Frame(self, bg=self.bg)
        self.tree = ttk.Treeview(self.tree_frame)

        # columns
        self.tree['columns'] = ['method', "r_2", "sse", "type"]
        self.tree.column('#0', width=120, minwidth=25)
        self.tree.column('method', anchor=W, width=120, minwidth=60)
        self.tree.column('r_2', anchor=CENTER, width=60)
        self.tree.column('sse', anchor=CENTER, width=60)
        self.tree.column('type', anchor=W, width=70)

        # headings
        self.tree.heading('#0', text='Label', anchor=W)
        self.tree.heading('method', text='Method', anchor=W)
        self.tree.heading('r_2', text='R Squared', anchor=CENTER)
        self.tree.heading('sse', text='SSE', anchor=CENTER)
        self.tree.heading('type', text='Type', anchor=W)

        # labels
        self.label_frame = Frame(self.tree_frame, bg=self.bg, height=450)

        # add canvas
        self.canvas_frame = Frame(self, bg=self.bg)
        self.canvas = FigureCanvasTkAgg(figure=plt.Figure(figsize=(10, 9), dpi=70), master=self.canvas_frame)
        self.toolbar = NavigationToolbar2Tk(self.canvas, self.canvas_frame)
        self.toolbar.update()
        self.canvas.get_tk_widget().pack(fill=BOTH)

        # bind widgets
        self.tree.bind('<ButtonRelease-1>', self.plot)

        # pack widgets
        self.tree_frame.pack(fill=BOTH, side=LEFT)
        self.canvas_frame.pack(fill=BOTH, side=RIGHT)
        self.tree.pack(fill=BOTH, side=TOP)
        self.label_frame.pack(fill=BOTH, side=BOTTOM)

        # Add menus ****************************************************************************************************
        self.main_menu = Menu(self)
        self.file_menu = Menu(self.main_menu, tearoff=False)
        self.edit_menu = Menu(self.main_menu, tearoff=False)
        self.fig_menu = Menu(self.main_menu, tearoff=False)
        self.add_menu = Menu(self.file_menu, tearoff=False)

        # add menus to main menu
        self.main_menu.add_cascade(label='File', menu=self.file_menu)
        self.main_menu.add_cascade(label='Edit', menu=self.edit_menu)
        self.main_menu.add_cascade(label='Fig', menu=self.fig_menu)
        self.file_menu.add_cascade(label='Add', menu=self.add_menu)

        # add commands
        self.add_menu.add_command(label='Isothermal', command=self.add_isothermal)
        self.add_menu.add_command(label='Kinetic', command=self.add_kinetic)  # todo: create these methods
        self.file_menu.add_command(label='Save Fit Data', command=self.save_fit)
        self.file_menu.add_command(label='Extract parameters', command=self.save_word)
        self.file_menu.add_separator()
        self.file_menu.add_command(label='Exit', command=self.quit)
        self.fig_menu.add_command(label='Save', command=self.save_canvas)
        self.fig_menu.add_command(label='Save all', command=self.save_canvas_all)

        self.config(menu=self.main_menu)

        # parameters
        self.value_dict = dict()

    def add_isothermal(self):
        filename = tkfd.askopenfilename(
            title="Open isothermal file",
            filetypes=[("xlsx file", "*.xlsx"), ("All file", "*.*")]
        )
        data = []
        name = ''
        if filename:
            try:
                filename = r"{}".format(filename)
                name = ".".join(filename.split('/')[-1].split(".")[:-1])
                data = load(filename)
            except ValueError:
                print("")
            except FileNotFoundError:
                pass
            values = {'name': name, 'path': filename, 'data': data}
            for name, func in iso.functions_fit().items():
                value = dict()
                try:
                    res = func(data)
                    value['name'] = name[4:].replace('_', ' ')
                    value['popt'] = res[0]
                    value['GOF'] = res[1]
                    value['pcov'] = res[2]
                    value['type'] = 'Isothermal'
                    value['ArgNum'] = iso.functions()[name[4:]].__code__.co_argcount - 1
                    # pprint.pprint(value)
                except RuntimeError:
                    value['name'] = name[4:].replace('_', ' ')
                    value['popt'] = None
                    value['GOF'] = (None, None)
                    value['pcov'] = None
                    value['type'] = 'Failed Isothermal'
                    value['ArgNum'] = iso.functions()[name[4:]].__code__.co_argcount - 1

                values[value['name']] = value

            self.value_dict[values['name']] = values

            self.add_value_to_tree()

    def add_kinetic(self):
        filename = tkfd.askopenfilename(
            title="Open Kinetic file",
            filetypes=[("xlsx file", "*.xlsx"), ("All file", "*.*")]
        )
        data = []
        name = ''
        if filename:
            try:
                filename = r"{}".format(filename)
                name = ".".join(filename.split('/')[-1].split(".")[:-1])
                data = load(filename)
            except ValueError:
                print("")
            except FileNotFoundError:
                pass
            values = {'name': name, 'path': filename, 'data': data}
            for name, func in kin.functions_fit().items():
                value = dict()
                try:
                    res = func(data)
                    value['name'] = name[4:].replace('_', ' ')
                    value['popt'] = res[0]
                    value['GOF'] = res[1]
                    value['pcov'] = res[2]
                    value['type'] = 'Kinetic'
                    #fixme
                    value['ArgNum'] = kin.functions()[name[4:]].__code__.co_argcount - 1
                    # pprint.pprint(value)
                except RuntimeError:
                    value['name'] = name[4:].replace('_', ' ')
                    value['popt'] = None
                    value['GOF'] = (None, None)
                    value['pcov'] = None
                    value['type'] = 'Failed Kinetic'
                    # fixme
                    value['ArgNum'] = kin.functions()[name[4:]].__code__.co_argcount - 1

                values[value['name']] = value

            self.value_dict[values['name']] = values

            self.add_value_to_tree()

    def add_value_to_tree(self):
        # pprint.pprint(self.value_dict)
        # delete every thing
        self.tree.delete(*self.tree.get_children())
        # add them from new
        for i, (label, values) in enumerate(self.value_dict.items()):
            self.tree.insert(parent='', index='end', iid=str(i), text=label)
            for j, (method, value) in enumerate(values.items()):
                if method in ['name', 'path', 'data']:
                    continue
                self.tree.insert(parent=str(i), index='end', iid=f"{i}.{j}", text="",
                                 values=(
                                     value['name'],
                                     np.round(value['GOF'][1], 4),
                                     np.round(value['GOF'][0], 1),
                                     value['type']
                                 ))

    def plot(self, e):
        item = self.tree.focus()
        parent = self.tree.parent(item)
        if parent == '':
            return
        else:
            label = self.tree.item(parent, 'text')
            values = self.value_dict[label]
            name = self.tree.item(item, 'values')[0]
            for widget in self.canvas_frame.winfo_children():
                widget.destroy()
            if values[name]['type'] == 'isothermal':
                self.canvas = iso.plot(values['data'][0], values['data'][1], name.replace(' ', '_'), self.canvas_frame,
                                       *values[name]['popt'], rsquared=values[name]['GOF'][1], sse=values[name]['GOF'][0],
                                       covariant=values[name]['pcov'])
            else:
                self.canvas = kin.plot(values['data'][0], values['data'][1], name.replace(' ', '_'), self.canvas_frame,
                                       *values[name]['popt'], rsquared=values[name]['GOF'][1], sse=values[name]['GOF'][0],
                                       covariant=values[name]['pcov'])

            self.toolbar = NavigationToolbar2Tk(self.canvas, self.canvas_frame)
            self.toolbar.update()
            self.canvas.get_tk_widget().pack()

    def save_canvas(self):
        root = fr'save\{self.date}'
        if not os.path.exists(root):
            os.makedirs(root)
        item = self.tree.focus()
        parent = self.tree.parent(item)
        if parent == '':
            return
        else:
            label = self.tree.item(parent, 'text')

        root = os.path.join(root, label, 'graphs')
        if not os.path.exists(root):
            os.makedirs(root)

        name = self.tree.item(item, 'values')[0]
        filename = os.path.join(root, f"{name}.png")
        self.canvas.print_png(filename)
        mbox.showinfo("Info", f'"{name}.png" is saved.')

    def save_canvas_all(self):
        root = fr'save\{self.date}'
        if not os.path.exists(root):
            os.makedirs(root)

        for item in self.tree.get_children():
            label = self.tree.item(item, 'text')
            root = os.path.join(root, label, 'graphs')
            if not os.path.exists(root):
                os.makedirs(root)
            for method in self.tree.get_children(item):
                values = self.value_dict[label]
                name = self.tree.item(method, 'values')[0]
                canvas = iso.plot(values['data'][0], values['data'][1], name.replace(' ', '_'), self.canvas_frame,
                                  *values[name]['popt'], rsquared=values[name]['GOF'][1], sse=values[name]['GOF'][0],
                                  covariant=values[name]['pcov'])
                filename = os.path.join(root, f"{name}.png")
                canvas.print_png(filename)

        mbox.showinfo("Info", f'all graphs are saved.')

    def save_fit(self):
        root = fr'save\{self.date}'
        if not os.path.exists(root):
            os.makedirs(root)

        for item in self.tree.get_children():
            label = self.tree.item(item, 'text')
            root = os.path.join(root, label, 'Fitted')
            if not os.path.exists(root):
                os.makedirs(root)
            for method in self.tree.get_children(item):
                values = self.value_dict[label]
                name = self.tree.item(method, 'values')[0]
                length = len(values['data'][0]) if len(values['data'][0]) >= 100 else 100
                x_fit = np.linspace(values['data'][0].min(), values['data'][0].max(), length)
                y_fit = iso.functions()[name.replace(' ', "_")](x_fit, *values[name]['popt'])
                filename = os.path.join(root, f"{name}.csv")
                data = np.array([x_fit, y_fit]).T
                np.savetxt(filename, data, delimiter=',')

        mbox.showinfo("Info", "fitted date are saved")

    def save_word(self):
        root = fr'save\{self.date}'
        if not os.path.exists(root):
            os.makedirs(root)

        for item in self.tree.get_children():
            doc = Document()
            doc.add_paragraph("الگوهای همدمایی و شاخص های بدست آمده", "caption")
            table = doc.add_table(rows=15, cols=5)
            table.style = 'Table Grid'
            label = self.tree.item(item, 'text')
            root = os.path.join(root, label, 'Parameters')
            if not os.path.exists(root):
                os.makedirs(root)
            filename = os.path.join(root, f"{label}.docx")
            values = self.value_dict[label]
            # pprint.pprint(values)
            headings = ["", "Isotherm model", "equations", "Parameters", "Data"]
            heading_cells = table.row_cells(0)
            for idx, cell in enumerate(heading_cells):
                par = cell.paragraphs[0]
                run = par.add_run(headings[idx])
                run.font.name = "Times New Roman"
                run.bold = True

            # Row Titles
            for row_num, (method, formula) in enumerate(zip(iso.methods, iso.formula_list), 1):
                method: list  # name, name in dictionary, number of parameters (int)
                cells = table.row_cells(row_num)
                # add meth names to the second column
                par = cells[1].paragraphs[0]
                run = par.add_run(method[0])
                run.font.name = "Times New Roman"
                # add equations to the third column
                par = cells[2].paragraphs[0]
                add_equation(par, formula[0])
                # add parameters names to the third column
                par = cells[3].paragraphs[0]
                add_parameters(par, list(formula[1]) + ['SSE', 'R^2'])
                # add parameters values to the forth column
                par = cells[4].paragraphs[0]
                print(method[1].replace('_', ' '), "is added")
                prop = values.get(method[1], {})
                add_parameters(par, list(prop.get('popt', [""] * method[2])) + list(prop.get('GOF', [""] * 2)))

            cell = table.cell(2, 0).merge(table.cell(4, 0))
            run = cell.paragraphs[0].add_run("Two parameters")
            run.font.name = "Times New Roman"
            rotate_paragraph(cell)
            cell = table.cell(5, 0).merge(table.cell(9, 0))
            run = cell.paragraphs[0].add_run("Three parameters")
            run.font.name = "Times New Roman"
            rotate_paragraph(cell)
            cell = table.cell(10, 0).merge(table.cell(13, 0))
            run = cell.paragraphs[0].add_run("Four parameters")
            run.font.name = "Times New Roman"
            rotate_paragraph(cell)
            cell = table.cell(14, 0)
            run = cell.paragraphs[0].add_run("Five parameters")
            run.font.name = "Times New Roman"
            rotate_paragraph(cell)

            doc.save(filename)


if __name__ == '__main__':
    App().mainloop()
