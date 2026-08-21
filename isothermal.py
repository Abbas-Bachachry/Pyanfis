import os.path
from typing import Callable
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.gridspec import GridSpec
from matplotlib.axes import Axes
from matplotlib.font_manager import FontProperties
import numpy as np
import openpyxl as opxl
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet
from scipy.optimize import curve_fit

# General Section ******************************************************************************************************
# utilis
methods = [
    # one parameter
    ['Henry', 'henry', 1],
    # two parameters
    ['Langmuir', 'langmuir', 2], ['Freundlich', 'freundlich', 2], ['Temkin', 'temkin', 2],
    # three parameters
    ['Redlich–Peterson', 'redlich peterson', 3],
    ['Sips', 'sips', 3], ['Toth', 'toth', 3], ['Khan', 'khan', 3], ['FTIRz Schlunder III', 'FTIRz schlunder III', 3],
    # four parameters
    ['Marczewski–Jaroniec', '', 4],
    ['Baudu\n(lower surface coverage)', 'baudu lower surface coverage', 4],
    ['FTIRz–Schlunder–IV', 'FTIRz schlunder IV', 4],
    ['FTIRz–Schlunder–IV\n(At high concentrations)', '', 4],
    # five parameters
    ['Fritz–Schlunder–V', 'FTIRz schlunder V', 5]
]

formula_list = [
    # one parameter
    ["$q_e=K_{He}C_e$", ('$K_{He}$',)],  # Henry
    # two parameters
    [r'$q_e=\frac{C_e K_L q_m}{1 + K_L C_e}$', ('$K_L$', '$q_m$')],  # Langmuir
    [r'$q_e=K_f C_e^{n_F}$', ('$n_F$', '$K_f$')],  # Freundlich
    [r'$q_e=B_{Te} ln(K_{Te} C_e)$', ('$B_{Te}$', '$K_{Te}$')],  # Temkin
    # three parameters
    [r'$q_e=\frac{K_{RP} C_e}{1+a_{RP} C_e^{B_{RP}}}$', ('$a_{RP}$', '$B_{RP}$', '$K_{RP}$')],  # Redlich–Peterson
    [r'$\frac{K_S q_{mS} C_e^{1/m_S}}{1+K_S C_e^{1/m_S}}$', ('$K_S$', '$q_{mS}$', '$m_S$')],  # Sips
    [r'$q_e=\frac{q_{mT} K_T C_e}{(1+(K_T C_e)^{n_T})^{1/n_T}}$', ('$q_{mT}$', '$K_T$', '$n_T$')],  # Toth
    [r'$\frac{q_{mK} b_K C_e}{(1+b_K C_e)^{a_K}}$', ('$q_{mK}$', '$b_K$', '$a_K$')],  # Khan
    [r'$q_e=\frac{q_{mFS} K_{FS} C_e}{1 + K_{FS} C_e^{n_{FS}}}$',
     ('$q_{mFS}$', '$K_{FS}$', '$n_{FS}$')],  # FTIRz–Schlunder–III
    # four parameters
    [r'$q_e=q_{mMJ} (\frac{(K_{MJ} C_e)^{n_{MJ}}}{1+(K_{MJ} C_e)^{n_{MJ}}})^{\frac{m_{MJ}}{n_{MJ}}}$',
     ()],  # Marczewski–Jaroniec
    [r'$q_e=\frac{q_{mB} b_B (C_e^{(1 + X + Y)})}{1 + b_B C_e^{(1+X)}}$',
     ('$q_{mB}$', '$b_B$', 'X', 'Y')],  # Baudu\n(lower surface coverage)
    [r'$q_e=\frac{A_{FS} C_e^{a_{FS}}}{1 + B_{FS} C_e^{b_{FS}}}$',
     ('$A_{FS}$', '$a_{FS}$', '$B_{FS}$', '$b_{FS}$')],  # FTIRz–Schlunder–IV
    [r'$q_e=\frac{A_{FS}}{B_{FS}} C_e^{{a_{FS}} - b_{FS}}$', ()],  # FTIRz–Schlunder–IV\n(At high concentrations)
    # five parameters
    [r'$q_e=\frac{q_{mFS5} K_1 C_e^{a_{FS}}}{1 + K_2 C_e^{b_{FS}}}$',
     ('$q_{mFS5}$', '$K_1$', '$a_{FS}$', '$K_2$', '$b_{FS}$')]  # Fritz–Schlunder–V
]

formula_dict = {
    'henry': ('henry\n$q_e=K_{He}.C_e$', ('$K_{He}$',)),
    # two parameters
    'langmuir': ('Langmuir\n'r'$q_e=\frac{C_e K_L q_m}{1 + K_L C_e}$', ('$K_L$', '$q_m$')),
    'freundlich': ('Freundlich\n'r'$q_e=K_f C_e^{n_F}$', ('$n_F$', '$K_f$')),
    'temkin': ('Temkin\n'r'$q_e=B_{Te} ln(K_{Te} C_e)$', ('$B_{Te}$', '$K_{Te}$')),
    'jovanovich': ('Jovanovich\n'r'$q_{mJV} (1-exp^{-K_{JV} C_e})$', ('$q_{mJV}$', '$K_{JV}$')),
    'jossens': ('Jossens\n'r'$\frac{K_J C_e}{1+C_e^{b_J}}$', ('$K_J$', '$b_J$')),
    # three parameters
    'activated_sludge': ('Activated Sludge\n'r'$K_m (\frac{C_e}{M})^\frac{1}{N_m}$', ('$M$', '$N_m$', '$K_m$')),
    'redlich_peterson': ('Redlich Peterson\n'r'$\frac{K_{RP} C_e}{1+a_{RP} C_e^{B_{RP}}}$',
                         ('$a_{RP}$', '$B_{RP}$', '$K_{RP}$')),
    'sips': ('Sips\n'r'$\frac{K_S q_{mS} C_e^{1/m_S}}{1+K_S C_e^{1/m_S}}$', ('$K_S$', '$q_{mS}$', '$m_S$')),
    'toth': ('Toth\n'r'$\frac{q_{mT} K_T C_e}{(1+(K_T C_e)^{n_T})^{1/n_T}}$', ('$q_{mT}$', '$K_T$', '$n_T$')),
    'brouers_sotolongo': ('Brouers Sotolongo\n'r'$\frac{q_{mBS}}{(1-e^{-K_{BS} C_e})^a}$',
                          ('$q_{mBS}$', '$K_{BS}$', '$a$')),
    'vieth_sladek': ('Vieth Sladek\n'r'$K_{VS} C_e + \frac{q_{mVS} b_{VS} C_e}{1 + b_{VS} C_e}$',
                     ('$k_{VS}$', '$q_{mVS}$', '$b_{VS}$')),
    'koble_corrigan': ('Koble Corrigan\n'r'$\frac{A_{KC} B_{KC} C_e^{n_{KC}}}{1+B_{KC} C_e^{n_{KC}}}$',
                       ('$A_{KC}$', '$B_{KC}$', '$n_{KC}$')),
    'khan': ('Khan\n'r'$\frac{q_{mK} b_K C_e}{(1+b_K C_e)^{a_K}}$', ('$q_{mK}$', '$b_K$', '$a_K$')),
    'hill': ('Hill\n'r'$\frac{q_{mH} C_e^{n_H}}{K_H+C_e^{n_H}}$', ('$q_{mH}$', '$n_H$', '$K_H$')),
    'FTIRz_schlunder_III': ('FTIRz Schlunder III\n'r'$\frac{q_{mFS} K_{FS} C_e}{1 + K_{FS} C_e^{n_{FS}}}$',
                            ('$q_{mFS}$', '$K_{FS}$', '$n_{FS}$')),
    'unilan': ('Unilan\n'r'$\frac{q_{mU}}{2s} \frac{ln(1 + K_U C_e e^s)}{1 + K_U C_e e^{-s}}$',
               ('$q_{mU}$', '$s$', '$K_U$')),
    'holl_krich': ('Holl Krich\n'r'$\frac{q_{mHK} K_{HK} C_e^{n_{HK}}}{1+K_{HK} C_e^{n_{HK}}}$',
                   ('$q_{mHK}$', '$K_{HK}$', '$n_{HK}$')),
    'radke_prausnitz_I': ('Radke Prausnitz I\n'r'$\frac{q_{mRPI} K_{RPI} C_e}{1 + K_{RPI} C_e^{m_{RPI}}}$',
                          ('$q_{mRPI}$', '$K_{RPI}$', '$m_{RPI}$')),
    'radke_prausnitz_II': ('Radke Prausnitz II\n'r'$\frac{q_{mRPI} K_{RPI} C_e}{1 + K_{RPI} C_e^{m_{RPI}}}$',
                           ('$q_{mRPI}$', '$K_{RPI}$', '$m_{RPI}$')),
    'radke_prausnitz_III': (
        'Radke Prausnitz III\n'r'$\frac{q_{mRPI} K_{RPI} C_e^{m_{RPI-1}}}{1 + K_{RPI} C_e^{m_{RPI-1}}}$',
        ('$q_{mRPI}$', '$K_{RPI}$', '$m_{RPI}$')),
    # four parameters
    'dubinin_radushkevich': ('Dubinin Radushkevich\n'r'$K_{mDR} e^{K_{DR} (R T ln(1+1/C_e))^2}$',
                             ('$K_{mDR}$', '$K_{DR}$', '$R$', '$T$')),
    'baudu': ('Baudu\n'r'$\frac{q_{mB} b_B (C_e^{(1 + X + Y)})}{1 + b_B C_e^{(1+X)}}$',
              ('$q_{mB}$', '$b_B$', 'X', 'Y')),
    'baudu_lower_surface_coverage': (
        'Baudu lower surface coverage\n'r'$\frac{q_{mB} b_B (C_e^{(1 + X + Y)})}{1 + b_B C_e^{(1+X)}}$',
        ('$q_{mB}$', '$b_B$', 'X', 'Y')),
    'FTIRz_schlunder_IV': ('FTIRz Schlunder IV\n'r'$\frac{A_{FS} C_e^{a_{FS}}}{1 + B_{FS} C_e^{b_{FS}}}$',
                           ('$A_{FS}$', '$a_{FS}$', '$B_{FS}$', '$b_{FS}$')),
    # five parameters
    'FTIRz_schlunder_V': ('FTIRz Schlunder V\n'r'$\frac{q_{mFS5} K_1 C_e^{a_{FS}}}{1 + K_2 C_e^{b_{FS}}}$',
                          ('$q_{mFS5}$', '$K_1$', '$a_{FS}$', '$K_2$', '$b_{FS}$')),
}


def functions() -> dict[str, Callable]:
    func_name = list(globals().keys())
    first_index = func_name.index('henry')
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


# Load date
def load(filename):
    """loads an Excel with two rows or two columns and returns a 2d array with two rows (input, output)"""
    if not os.path.exists(filename):
        raise FileNotFoundError(f'no such file as : {filename}')

    # with open(filename, 'rb') as excel:
    #     data = pd.read_excel(excel).to_numpy()
    wb: Workbook = opxl.load_workbook(filename)
    sheet_name = wb.sheetnames[0]
    ws: Worksheet = wb[sheet_name]
    values = []
    for value in ws.values:
        values.append(list(value))

    values = np.array(values)
    if values.shape[0] != 2:
        values = values.T

    if values.shape[0] != 2:
        raise ValueError(f'unacceptable shape {values.shape}')

    print(f'"{filename}" is loaded.')

    return values


# plots
def plot(x, y, func, master, *args, rsquared, sse, covariant):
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
    axs[0].set_title('$C_e vs. q_e$', title_font)
    # modify labels
    label_font = dict(size=26, fontweight='bold', family='Times New Roman', style='normal')
    axs[0].set_xlabel('$C_e$ (mg/L)', label_font)
    axs[0].set_ylabel('$q_e$ (mg/g)', label_font)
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


# One parameter functions **********************************************************************************************
# Henry function
def henry(c, k):
    return c * k


def fit_henry(data):
    print('performing henry fitting ...')
    c_e, q_e = data
    p0 = 0.0758542895630636

    popt, pcov = curve_fit(henry, c_e, q_e, p0, maxfev=5000)
    y_pred = henry(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Two parameter functions **********************************************************************************************
# Langmuir function
def langmuir(c, q_ml, k):
    return (c * k * q_ml) / (1 + k * c)


def fit_langmuir(data):
    print('performing langmuir fitting ...')
    c_e, q_e = data
    p0 = [0.0539501186666072, 0.530797553008973]

    popt, pcov = curve_fit(langmuir, c_e, q_e, p0, maxfev=5000)
    y_pred = langmuir(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Freundlich function
def freundlich(c, n_f, k):
    return k * c ** (1 / n_f)


def fit_freundlich(data):
    print('performing freundlich fitting ...')
    c_e, q_e = data
    p0 = [0.779167230102011, 0.934010684229183]

    popt, pcov = curve_fit(freundlich, c_e, q_e, p0, maxfev=5000)
    y_pred = freundlich(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Temkin function
def temkin(c, b, k):
    return b * np.log(k * c)


def fit_temkin(data):
    print('performing temkin fitting ...')
    c_e, q_e = data
    p0 = [0.779167230102011, 0.934010684229183]
    bounds = [[0, 0], [np.inf, np.inf]]

    popt, pcov = curve_fit(temkin, c_e, q_e, p0, bounds=bounds, maxfev=5000)
    y_pred = temkin(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Jovanovich function
def jovanovich(c, q, k):
    return q * (1 - np.exp(-k * c))


def fit_jovanovich(data):
    print('performing jovanovich fitting ...')
    c_e, q_e = data
    p0 = [0.694828622975817, 0.317099480060861]

    popt, pcov = curve_fit(jovanovich, c_e, q_e, p0, maxfev=5000)
    y_pred = jovanovich(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Jossens
def jossens(c, k, b):
    return k * c / (1 + c ** b)


def fit_jossens(data):
    print('performing jossens fitting ...')
    c_e, q_e = data
    p0 = [0.910647594429523, 0.181847028302852]

    popt, pcov = curve_fit(jossens, c_e, q_e, p0, maxfev=5000)
    y_pred = jossens(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Three parameter functions ********************************************************************************************
# Activated Sludge function
def activated_sludge(c, m, n_f, k):
    return k * (c / m) ** (1 / n_f)


def fit_activated_sludge(data):
    print('performing Activated Sludge fitting ...')
    c_e, q_e = data
    p0 = [0.910489901860697, 0.276025076998578, 0.934]

    popt, pcov = curve_fit(activated_sludge, c_e, q_e, p0, maxfev=5000)
    y_pred = activated_sludge(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Redlich-Peterson function
def redlich_peterson(c, a, b, k):
    return (k * c) / (1 + a * c ** b)


def fit_redlich_peterson(data):
    print('performing Redlich-Peterson fitting ...')
    c_e, q_e = data
    p0 = [0.689214503140008, 0.748151592823709, 0.450541598502498]

    popt, pcov = curve_fit(redlich_peterson, c_e, q_e, p0, maxfev=5000)
    y_pred = redlich_peterson(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Sips function
def sips(c, k, q, m):
    return (k * q * c ** (1 / m)) / (1 + k * c ** (1 / m))


def fit_sips(data):
    print('performing Sips fitting ...')
    c_e, q_e = data
    p0 = [0.0838213779969326, 0.228976968716819, 0.91333736150167]

    popt, pcov = curve_fit(sips, c_e, q_e, p0, maxfev=5000)
    y_pred = sips(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Toth function
def toth(c, q, k, n):
    return (k * q * c) / ((1 + (k * c) ** n) ** (1 / n))


def fit_toth(data):
    print('performing Toth fitting ...')
    c_e, q_e = data
    p0 = [0.116034964194765, 0.0344460805029088, 0.938744359656398]

    def toth(c, q, k, n):
        return (k * q * c) / ((1 + (k * c) ** n) ** (1 / n))

    popt, pcov = curve_fit(toth, c_e, q_e, p0, maxfev=5000)
    y_pred = toth(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Brouers-Sotolongo function
def brouers_sotolongo(c, q, k, a):
    return q / ((1 - np.exp(-k * c)) ** a)


def fit_brouers_sotolongo(data):
    print('performing Brouers-Sotolongo fitting ...')
    c_e, q_e = data
    p0 = [0.996134716626885, 0.978253496878296, 0.0781755287531837]

    popt, pcov = curve_fit(brouers_sotolongo, c_e, q_e, p0, maxfev=5000)

    y_pred = brouers_sotolongo(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Vieth-Sladek function
def vieth_sladek(c, k, q, b):
    return k * c + q * b * c / (1 + b * c)


def fit_vieth_sladek(data):
    print('performing Vieth-Sladek fitting ...')
    c_e, q_e = data
    p0 = [0.442678269775446, 0.106652770180584, 0.961898080855054]

    popt, pcov = curve_fit(vieth_sladek, c_e, q_e, p0, maxfev=5000)

    y_pred = vieth_sladek(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Koble-Corrigan
def koble_corrigan(c, a, b, n):
    return (a * b * c ** n) / (1 + b * c ** n)


def fit_koble_corrigan(data):
    print('performing Koble-Corrigan fitting ...')
    c_e, q_e = data
    p0 = [0.00463422413406744, 0.774910464711502, 0.817303220653433]

    popt, pcov = curve_fit(koble_corrigan, c_e, q_e, p0, maxfev=5000)

    y_pred = koble_corrigan(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Khan
def khan(c, q, b, a):
    return (q * b * c) / (1 + b * c) ** a


def fit_khan(data):
    print('performing Khan fitting ...')
    c_e, q_e = data
    p0 = [0.86869470536351, 0.0844358455109103, 0.399782649098896]
    bounds = [0.0001, np.inf]

    popt, pcov = curve_fit(khan, c_e, q_e, p0, bounds=bounds, maxfev=5000)

    y_pred = khan(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Hill
def hill(c, q, n, k):
    return (q * c ** n) / (k + c ** n)


def fit_hill(data):
    print('performing Hill fitting ...')
    c_e, q_e = data
    p0 = [0.259870402850654, 0.800068480224308, 0.431413827463545]

    popt, pcov = curve_fit(hill, c_e, q_e, p0, maxfev=5000)

    y_pred = hill(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# FTIRz Schlunder III
def FTIRz_schlunder_III(c, q, k, n):
    return (q * k * c) / (1 + k * c ** n)


def fit_FTIRz_schlunder_III(data):
    print('performing FTIRz Schlunder III fitting ...')
    c_e, q_e = data
    p0 = [0.26380291652199, 0.145538980384717, 0.136068558708664]

    popt, pcov = curve_fit(FTIRz_schlunder_III, c_e, q_e, p0, maxfev=5000)

    y_pred = FTIRz_schlunder_III(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Unilan
def unilan(c, q, s, k):
    return (q / (2 * s)) * np.log((1 + k * c * np.exp(s))) / (1 + k * c * np.exp(-s))


def fit_unilan(data):
    print('performing Unilan fitting ...')
    c_e, q_e = data
    p0 = [0.0826167751235908, 0.646313010111265, 0.709364830858073]
    bounds = [0.0001, np.inf]

    popt, pcov = curve_fit(unilan, c_e, q_e, p0, bounds=bounds, maxfev=5000)

    y_pred = unilan(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Holl-Krich
def holl_krich(c, q, k, n):
    return (q * k * c ** n) / (1 + k * c ** n)


def fit_holl_krich(data):
    print('performing Holl-Krich fitting ...')
    c_e, q_e = data
    p0 = [0.473288848902729, 0.351659507062997, 0.830828627896291]

    popt, pcov = curve_fit(holl_krich, c_e, q_e, p0, maxfev=5000)

    y_pred = holl_krich(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Radke Prausnitz I
def radke_prausnitz_I(c, q, k, m):
    return (q * k * c) / (1 + k * c ** m)


def fit_radke_prausnitz_I(data):
    print('performing Radke Prausnitz I fitting ...')
    c_e, q_e = data
    p0 = [0.340385726666133, 0.585267750979777, 0.223811939491137]

    popt, pcov = curve_fit(radke_prausnitz_I, c_e, q_e, p0, maxfev=5000)

    y_pred = radke_prausnitz_I(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Radke Prausnitz II
def radke_prausnitz_II(c, q, k, m):
    return (q * k * c) / (1 + k * c ** m)


def fit_radke_prausnitz_II(data):
    print('performing Radke Prausnitz II fitting ...')
    c_e, q_e = data
    p0 = [0.751267059305653, 0.255095115459269, 0.505957051665142]

    popt, pcov = curve_fit(radke_prausnitz_II, c_e, q_e, p0, maxfev=5000)

    y_pred = radke_prausnitz_II(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Radke Prausnitz III
def radke_prausnitz_III(c, q, k, m):
    return (q * k * c ** (m - 1)) / (1 + k * c ** (m - 1))


def fit_radke_prausnitz_III(data):
    print('performing Radke Prausnitz III fitting ...')
    c_e, q_e = data
    p0 = [0.699076722656686, 0.890903252535799, 0.959291425205444]

    popt, pcov = curve_fit(radke_prausnitz_III, c_e, q_e, p0, maxfev=5000)

    y_pred = radke_prausnitz_III(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Four parameter functions *********************************************************************************************
# Dubinin-Radushkevich function
def dubinin_radushkevich(c, k_mdr, k_dr, r, t):
    return k_mdr * np.exp(-k_dr * (r * t * np.log(1 + 1 / c) ** 2))


def fit_dubinin_radushkevich(data):
    print('performing Dubinin-Radushkevich fitting ...')
    c_e, q_e = data
    p0 = [0.0344460805029088, 0.438744359656398, 0.438744359656398, 0.438744359656398]

    popt, pcov = curve_fit(dubinin_radushkevich, c_e, q_e, p0, maxfev=5000)
    y_pred = dubinin_radushkevich(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Baudu
def baudu(c, q, b, x, y):
    return q * b * c ** (1 + x + y) / (1 + b * c ** (1 + x))


def fit_baudu(data):
    print('performing Baudu fitting ...')
    c_e, q_e = data
    p0 = [0.473288848902729, 0.351659507062997, 0.830828627896291, 0.585264091152724]

    popt, pcov = curve_fit(baudu, c_e, q_e, p0, maxfev=5000)
    y_pred = baudu(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Baudu lower surface coverage
def baudu_lower_surface_coverage(c, q, b, x, y):
    return q * b * c ** (1 + x + y) / (1 + b * c)


def fit_baudu_lower_surface_coverage(data):
    print('performing Baudu lower surface coverage fitting ...')
    c_e, q_e = data
    p0 = [0.473288848902729, 0.351659507062997, 0.830828627896291, 0.585264091152724]

    popt, pcov = curve_fit(baudu_lower_surface_coverage, c_e, q_e, p0, maxfev=5000)
    y_pred = baudu_lower_surface_coverage(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# FTIRz Schlunder IV
def FTIRz_schlunder_IV(c, A, a, B, b):
    return A * c ** a / (1 + B * c ** b)


def fit_FTIRz_schlunder_IV(data):
    print('performing FTIRz Schlunder IV fitting ...')
    c_e, q_e = data
    p0 = [0.54972360829114, 0.91719366382981, 0.285839018820374, 0.757200229110721]

    popt, pcov = curve_fit(FTIRz_schlunder_IV, c_e, q_e, p0, maxfev=5000)
    y_pred = FTIRz_schlunder_IV(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


# Five parameter functions *********************************************************************************************
# FTIRz Schlunder V

def FTIRz_schlunder_V(c, q, k1, a, k2, b):
    return q * k1 * c ** a / (1 + k2 * c ** b)


def fit_FTIRz_schlunder_V(data):
    print('performing FTIRz Schlunder V fitting ...')
    c_e, q_e = data
    p0 = [0.753729094278495, 0.380445846975357, 0.285839018820374, 0.757200229110721, 0.567821640725221]

    popt, pcov = curve_fit(FTIRz_schlunder_V, c_e, q_e, p0, maxfev=5000)
    y_pred = FTIRz_schlunder_V(c_e, *popt)
    ss_res = np.sum((q_e - y_pred) ** 2)
    ss_tot = np.sum((q_e - np.mean(q_e)) ** 2)
    r_2 = 1 - ss_res / ss_tot

    return popt, (ss_res, r_2), np.diag(pcov)


if __name__ == '__main__':
    exp_data = load(r'..\input\adiabatic\Apple Isothermal.xlsx')
    # print()
    # print('Two Parameter Functions')
    # print(fit_henry(exp_data))
    # print(fit_langmuir(exp_data))
    # print(fit_freundlich(exp_data))
    # print(fit_temkin(exp_data))
    # print(fit_jovanovich(exp_data))
    # print(fit_jossens(exp_data))
    # print()
    # print('Three Parameter Functions')
    # print(fit_activated_sludge(exp_data))
    # print(fit_redlich_peterson(exp_data))
    # print(fit_sips(exp_data))
    # print(fit_toth(exp_data))
    # print(fit_brouers_sotolongo(exp_data))
    # print(fit_vieth_sladek(exp_data))
    # print(fit_koble_corrigan(exp_data))
    # # print(fit_khan(exp_data))
    # print(fit_hill(exp_data))
    # print(fit_FTIRz_schlunder_III(exp_data))
    # print(fit_unilan(exp_data))
    # print(fit_holl_krich(exp_data))
    # print(fit_radke_prausnitz_I(exp_data))
    # print(fit_radke_prausnitz_II(exp_data))
    # print(fit_radke_prausnitz_III(exp_data))
    # print()
    # print('Four Parameter Functions')
    # print(fit_dubinin_radushkevich(exp_data))
    # print(fit_baudu(exp_data))
    # print(fit_baudu_lower_surface_coverage(exp_data))
    # print(fit_FTIRz_schlunder_IV(exp_data))
    # print()
    # print('Five Parameter Functions')
    # print(fit_FTIRz_schlunder_V(exp_data))
    # print()

    # names = list(functions().keys())
    # func = []
    # for name in names:
    #     func.append((name, functions()[name].__code__.co_argcount - 1))
    #
    # print(func)

    res = fit_FTIRz_schlunder_V(exp_data)
    plot(exp_data[0], exp_data[1], 'FTIRz_schlunder_V', None, *res[0], rsquared=res[1][1], sse=res[1][0],
         covariant=res[2])
