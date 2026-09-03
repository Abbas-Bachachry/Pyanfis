from typing import Callable
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.gridspec import GridSpec
from matplotlib.axes import Axes
from matplotlib.font_manager import FontProperties
import numpy as np
from scipy.optimize import curve_fit
from utilis import load, errors

# General Section ******************************************************************************************************
# utilis
methods = [
    ['Fractional power (FP)', 'henry', 2],
    ['Pseudo first order (PFO)', 'langmuir', 2],
    ['Pseudo second order (PSO)', 'redlich peterson', 2],
    ['Ritchie second order', 'sips', 2],
    ['Mixed 1, 2 order (MOE)', '', 3],
    ['Fractal–like pseudo second order (FPSO)', 'baudu lower surface coverage', 3],
]

formula_list = [
    ["$q=k t^v$", ('k', 'v')],  # FP_Fractional_power
    ['$q=q_e (1-e^{K t})$', ('$q_e$', 'k')],  # PFO_Pseudo_first_order
    [r'$q=\frac{q_e^2 k t}{1 - q_e k t}$', ('$q_e$', 'k')],  # PSO_Pseudo_second_order
    [r'$q=q_e (1-e^{-k t})^n$', ('$q_e$', 'k', 'n')],  # Avrami
    [r'$q=q_e (1-\frac{1}{b + k t})$', ('$q_e$', 'k', 'b')],  # MSO_Modified_second_order
]

formula_dict = {
    'FP_Fractional_power': ('FP: Fractional power\n$q=K t^v$', ('k', 'v')),
    'PFO_Pseudo_first_order': ('PFO: Pseudo first order\n$q=q_e (1-e^{-k t})$', ('$q_e$', 'k')),
    'PSO_Pseudo_second_order': ('PSO: Pseudo second order\n'r'$q=\frac{q_e^2 k t}{1 - q_e k t}$', ('$q_e$', 'k')),
    'Avrami': ('Avrami\n'r'$q=q_e (1-e^{k t})^n$', ('$q_e$', 'k', 'n')),
    'MSO_Modified_second_order': ('MSO: Modified second order\n'r'$q=q_e (1-\frac{1}{b + k t})$', ('$q_e$', 'k', 'b')),
}


def functions() -> dict[str, Callable]:
    func_name = list(globals().keys())
    first_index = func_name.index('FP_Fractional_power')
    func_name = func_name[first_index:-2]

    func_dict = dict()
    for name in func_name:
        if name.startswith('fit_'):
            continue
        func_dict[name] = globals()[name]

    return func_dict


def functions_fit() -> dict[str, Callable]:
    func_dict = dict()
    for name, func in globals().items():
        if name.startswith('fit_'):
            func_dict[name] = func

    return func_dict


# plots
def plot(x, y, func: str | Callable, master, *args, rsquared, sse, covariant):
    if isinstance(func, str):
        func = functions()[func]

    name = func.__name__

    x_fit = np.linspace(x.min(), x.max(), 100)
    y_fit = func(x_fit, *args)

    fig = plt.Figure(figsize=(10, 9), dpi=70)
    if master is None:
        fig = plt.figure(figsize=(9, 9))
    gs = GridSpec(3, 3)
    axs: list[Axes] = [
        fig.add_subplot(gs[0:2, :]),
        fig.add_subplot(gs[2, 0]),
        fig.add_subplot(gs[2, 1]),
        fig.add_subplot(gs[2, 2]),
    ]

    axs[0].plot(x, y, 'b*', label='experimental data')
    axs[0].plot(x_fit, y_fit, 'r', label='fitted data')
    legend_font = FontProperties(family='Times New Roman', style='normal', weight='bold', size=18)
    axs[0].legend(prop=legend_font).set_frame_on(False)
    title_font = dict(size=26, fontweight='bold', family='Times New Roman', style='normal')
    axs[0].set_title('t vs. q', title_font)
    # modify labels
    label_font = dict(size=26, fontweight='bold', family='Times New Roman', style='normal')
    axs[0].set_xlabel('t', label_font)
    axs[0].set_ylabel('q', label_font)
    # modify ticks
    tick_font = FontProperties(family='Times New Roman', style='normal', weight='bold', size=18)
    axs[0].set_xticklabels(axs[0].get_xticklabels(), fontproperties=tick_font)
    axs[0].set_yticklabels(axs[0].get_yticklabels(), fontproperties=tick_font)
    axs[0].tick_params(axis='both', which='both', direction='in', width=3)
    # axs[0].tick_params(axis='both', which='major', labelsize=18, labelfontfamily='Times New Roman')
    # axs[0].ticklabel_params(fontweight='')
    for spin in axs[0].spines.values():
        spin.set_linewidth(3)

    axs[1].axis('off')
    txt_font = dict(size=25, fontweight='bold', family='Times New Roman')
    axs[1].text(-.4, 0, formula_dict.get(name)[0], txt_font)
    axs[2].axis('off')
    txt_font = dict(size=20, fontweight='bold', family='Times New Roman')
    txt = ''
    for key, value in zip(formula_dict.get(name)[1], args):
        txt += f'{key} = {value:.3f}\n'
    axs[2].text(0, 0, txt, txt_font)
    txt_font = dict(size=24, fontweight='bold', family='Times New Roman')
    cov = [np.round(c, 7) if c <= 1 else np.round(c, 1) for c in covariant]
    cov_txt = ",\n  ".join(map("{:.3e}".format, cov))
    txt = f'$R^2$ = {rsquared:.3f}\nSSE = {sse:.3e}\nCov. :\n[ {cov_txt} ]'
    axs[3].axis('off')
    axs[3].text(0, -0.4, txt, txt_font)
    if master is None:
        fig.show()
    return FigureCanvasTkAgg(fig, master)


# FP_Fractional_power function
def FP_Fractional_power(t, k, v):
    return k * t ** v


def fit_FP_Fractional_power(data):
    print('performing FP: Fractional power fitting ...')
    t, q = data
    p0 = [0.757740130578333, 0.743132468124916]

    popt, pcov = curve_fit(FP_Fractional_power, t, q, p0, maxfev=5000)
    y_pred = FP_Fractional_power(t, *popt)

    return popt, errors(q, y_pred), np.diag(pcov)


# PFO_Pseudo_first_order function
def PFO_Pseudo_first_order(t, qe, k):
    return qe * (1 - np.exp(-k * t))


def fit_PFO_Pseudo_first_order(data):
    print('performing PFO: Pseudo first order fitting ...')
    t, q = data
    p0 = [0.706046088019609, 0.171186687811562]

    popt, pcov = curve_fit(PFO_Pseudo_first_order, t, q, p0, maxfev=5000)
    y_pred = FP_Fractional_power(t, *popt)

    return popt, errors(q, y_pred), np.diag(pcov)


# PSO_Pseudo_second_order function
def PSO_Pseudo_second_order(t, qe, k):
    return (qe ** 2 * k) * t / (1 + qe * k * t)


def fit_PSO_Pseudo_second_order(data):
    print('performing PSO: Pseudo second order fitting ...')
    t, q = data
    p0 = [0.694828622975817, 0.655477890177557]

    popt, pcov = curve_fit(PSO_Pseudo_second_order, t, q, p0, maxfev=5000)
    y_pred = FP_Fractional_power(t, *popt)

    return popt, errors(q, y_pred), np.diag(pcov)


# Avrami
def Avrami(t, qe, k, n):
    return qe * (1 - np.exp(-k * t)) ** n


def fit_Avrami(data):
    print('performing Avrami fitting ...')
    t, q = data
    p0 = [0.186872604554379, 0.489764395788231, 0.445586200710899]

    popt, pcov = curve_fit(Avrami, t, q, p0, maxfev=5000)
    y_pred = Avrami(t, *popt)

    return popt, errors(q, y_pred), np.diag(pcov)


# MSO_Modified_second_order
def MSO_Modified_second_order(t, qe, k, b):
    return qe * (1 - 1 / (b + k * t))


def fit_MSO_Modified_second_order(data):
    print('performing Avrami fitting ...')
    t, q = data
    p0 = [0.910489901860697, 0.276025076998578, 0.934]

    popt, pcov = curve_fit(MSO_Modified_second_order, t, q, p0, maxfev=5000)
    y_pred = MSO_Modified_second_order(t, *popt)

    return popt, errors(q, y_pred), np.diag(pcov)


if __name__ == '__main__':
    exp_data = load(r'..\input\senitic\Apple Kinetic.xlsx')
    res = fit_MSO_Modified_second_order(exp_data)
    plot(exp_data[0], exp_data[1], 'MSO_Modified_second_order', None, *res[0], rsquared=res[1][1], sse=res[1][0],
         covariant=res[2])
