import os.path
import urllib.request
from typing import Literal
import numpy as np

import openpyxl as opxl
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.table import _Cell
from lxml import etree
import latex2mathml.converter as lmc

GREEK = {
    r"\alpha": "α",
    r"\beta": "β",
    r"\gamma": "γ",
    r"\delta": "δ",
    r"\epsilon": "ϵ",
    r"\varepsilon": "ε",
    r"\theta": "θ",
    r"\lambda": "λ",
    r"\mu": "μ",
    r"\nu": "ν",
    r"\pi": "π",
    r"\rho": "ρ",
    r"\sigma": "σ",
    r"\tau": "τ",
    r"\phi": "ϕ",
    r"\varphi": "φ",
    r"\omega": "ω",
    r"\Gamma": "Γ",
    r"\Delta": "Δ",
    r"\Theta": "Θ",
    r"\Lambda": "Λ",
    r"\Pi": "Π",
    r"\Sigma": "Σ",
    r"\Phi": "Φ",
    r"\Omega": "Ω",
}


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


def errors(data, fit):
    ss_res = np.sum((data - fit) ** 2)
    ss_tot = np.sum((data - np.mean(data)) ** 2)
    r_2 = 1 - ss_res / ss_tot
    return ss_res, r_2

# Latex
def add_text(parent, text):
    run = OxmlElement("m:r")
    text_element = OxmlElement('m:t')
    text_element.text = text
    run.append(text_element)
    parent.append(run)
    return run


def make_expression(text=None):
    e = OxmlElement("m:e")
    if text is not None:
        add_text(e, text)
    return e


def add_subscript(parent, base, subscript):
    subscript_element = OxmlElement("m:sSub")

    base_element = (
        make_expression(base)
        if isinstance(base, str)
        else base
    )

    subscript_element_value = OxmlElement("m:sub")
    if isinstance(subscript, str):
        add_text(subscript_element_value, subscript)
    else:
        subscript_element_value.append(subscript)

    subscript_element.append(base_element)
    subscript_element.append(subscript_element_value)
    parent.append(subscript_element) if parent is not None else None
    return subscript_element


def add_superscript(parent, base, exponent):
    superscript_element = OxmlElement("m:sSup")

    base_element = (
        make_expression(base)
        if isinstance(base, str)
        else base
    )

    exponent_element = OxmlElement("m:sup")
    if isinstance(exponent, str):
        add_text(exponent_element, exponent)
    else:
        exponent_element.append(exponent)

    superscript_element.append(base_element)
    superscript_element.append(exponent_element)
    parent.append(superscript_element) if parent is not None else None
    return superscript_element


def add_fraction(parent, numerator, denominator):
    fraction = OxmlElement("m:f")
    # fraction style: bar, skewed, or noBar
    fraction_prop = OxmlElement("m:fPr")
    fraction_prop.set(qn("m:type"), "bar")

    numerator_element = OxmlElement("m:num")
    if isinstance(numerator, str):
        numerator_expression = OxmlElement("m:e")
        add_text(numerator_expression, numerator)
    else:
        numerator_expression = numerator
    numerator_element.append(numerator_expression)

    denominator_element = OxmlElement("m:den")
    if isinstance(denominator, str):
        denominator_expression = OxmlElement("m:e")
        add_text(denominator_expression, denominator)
    else:
        denominator_expression = denominator
    denominator_element.append(denominator_expression)

    fraction.append(numerator_element)
    fraction.append(denominator_element)
    parent.append(fraction) if parent is not None else None
    return fraction


def extract_group(text, start):
    """
    Extract {...} starting at position start.

    Returns:
        content, position_after_group
    """

    if text[start] != "{":
        raise ValueError("Expected '{'")

    depth = 0

    for i in range(start, len(text)):
        if text[i] == "{":
            depth += 1

        elif text[i] == "}":
            depth -= 1

            if depth == 0:
                return text[start + 1:i], i + 1

    raise ValueError("Unmatched '{'")


def parse_latex(text):
    """
    Convert a LaTeX expression into an OMML m:e element.
    """

    text = text.strip()

    # Remove surrounding $...$
    if text.startswith("$") and text.endswith("$"):
        text = text[1:-1]

    expression = OxmlElement("m:e")

    i = 0

    while i < len(text):

        # -------------------------------------------------
        # Ignore whitespace
        # -------------------------------------------------
        if text[i].isspace():
            i += 1
            continue

        # -------------------------------------------------
        # \frac{...}{...}
        # -------------------------------------------------
        if text.startswith(r"\frac", i):

            i += len(r"\frac")

            while i < len(text) and text[i].isspace():
                i += 1

            numerator, i = extract_group(text, i)

            while i < len(text) and text[i].isspace():
                i += 1

            denominator, i = extract_group(text, i)

            num_expr = parse_latex(numerator)
            den_expr = parse_latex(denominator)

            fraction = OxmlElement("m:f")

            fpr = OxmlElement("m:fPr")
            fpr.set(qn("m:type"), "bar")
            fraction.append(fpr)

            num = OxmlElement("m:num")
            num.append(num_expr)

            den = OxmlElement("m:den")
            den.append(den_expr)

            fraction.append(num)
            fraction.append(den)

            expression.append(fraction)

            continue

        # -------------------------------------------------
        # \sqrt{...}
        # -------------------------------------------------
        if text.startswith(r"\sqrt", i):

            i += len(r"\sqrt")

            while i < len(text) and text[i].isspace():
                i += 1

            content, i = extract_group(text, i)

            rad = OxmlElement("m:rad")

            rad_pr = OxmlElement("m:radPr")
            deg_hide = OxmlElement("m:degHide")
            deg_hide.set(qn("m:val"), "1")

            rad_pr.append(deg_hide)
            rad.append(rad_pr)

            degree = OxmlElement("m:deg")
            rad.append(degree)

            rad.append(parse_latex(content))

            expression.append(rad)

            continue

        # -------------------------------------------------
        # Greek symbols
        # -------------------------------------------------
        if text[i] == "\\":

            matched = False

            for command, symbol in sorted(
                    GREEK.items(),
                    key=lambda x: len(x[0]),
                    reverse=True
            ):

                if text.startswith(command, i):
                    add_text(expression, symbol)

                    i += len(command)
                    matched = True
                    break

            if matched:
                continue

        # -------------------------------------------------
        # Subscript
        # -------------------------------------------------
        if text[i] == "_":

            i += 1

            if i >= len(text):
                break

            if text[i] == "{":

                content, i = extract_group(text, i)

                # Apply subscript to the previous element
                previous = expression[-1]
                expression.remove(previous)
                if not previous.tag == qn("m:e"):
                    base = make_expression()
                    base.append(previous)
                else:
                    base = previous

                add_subscript(
                    expression,
                    base,
                    parse_latex(content)
                )

            else:

                subscript = text[i]
                i += 1

                previous = expression[-1]
                expression.remove(previous)
                if not previous.tag == qn("m:e"):
                    base = make_expression()
                    base.append(previous)
                else:
                    base = previous

                add_subscript(
                    expression,
                    base,
                    subscript
                )

            continue

        # -------------------------------------------------
        # Superscript
        # -------------------------------------------------
        if text[i] == "^":

            i += 1

            if i >= len(text):
                break

            if text[i] == "{":

                content, i = extract_group(text, i)

                previous = expression[-1]
                expression.remove(previous)
                if not previous.tag == qn("m:e"):
                    base = make_expression()
                    base.append(previous)
                else:
                    base = previous

                add_superscript(
                    expression,
                    base,
                    parse_latex(content)
                )

            else:

                exponent = text[i]
                i += 1

                previous = expression[-1]
                expression.remove(previous)
                if not previous.tag == qn("m:e"):
                    base = make_expression()
                    base.append(previous)
                else:
                    base = previous

                add_superscript(
                    expression,
                    base,
                    exponent
                )

            continue

        # -------------------------------------------------
        # Braces used only for grouping
        # -------------------------------------------------
        if text[i] == "{":
            content, i = extract_group(text, i)

            expression.append(
                parse_latex(content)
            )

            continue

        # -------------------------------------------------
        # Parentheses grouping
        # -------------------------------------------------

        if text[i] == "(":

            depth = 1
            j = i + 1

            while j < len(text) and depth > 0:

                if text[j] == "(":
                    depth += 1

                elif text[j] == ")":
                    depth -= 1

                j += 1

            if depth != 0:
                raise ValueError("Unmatched '('")

            content = text[i + 1:j - 1]

            # group = OxmlElement("m:e")

            # parenthesis
            delimiter = OxmlElement("m:d")

            # delimeter properties
            dpr = OxmlElement("m:dPr")

            beg = OxmlElement("m:begChr")
            beg.set(qn("m:val"), "(")

            end = OxmlElement("m:endChr")
            end.set(qn("m:val"), ")")

            dpr.append(beg)
            dpr.append(end)

            delimiter.append(dpr)

            # Mathematical content
            group = parse_latex(content)
            delimiter.append(group)

            expression.append(delimiter)

            i = j

            continue

        # -------------------------------------------------
        # Normal characters
        # -------------------------------------------------

        # Collect consecutive ordinary characters
        start = i

        while (
                i < len(text)
                and text[i] not in r"_^{}\\"
        ):
            i += 1

        ordinary = text[start:i]

        if ordinary:
            add_text(expression, ordinary)

    return expression


def get_xslt_path():
    """
    Locate MML2OMML.XSL file locally, or download it if missing
    """
    local_path = "MML2OMML.XSL"

    # 1. Chek if it is already in the current working directory
    if os.path.exists(local_path):
        return local_path

    # 2. Chek common Microsoft Office installation path (Window)
    window_path = [
        r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL",
        r"C:\Program Files (x86)\Microsoft Office\root\Office16\MML2OMML.XSL"
    ]
    for path in window_path:
        if os.path.exists(path):
            print(f"Found XSLT at: {path}")
            return path

    # 3. If not found locally (Mac/Linux or no local Office), download it
    print(f"'{local_path}' not Found locally, Downloading from GitHub...")
    # Using a reliable open-source mirror of the Microsoft XSLT file
    url = "https://raw.githubusercontent.com/transpect/docx_modify-lib/master/xsl/mml2omml.xsl"

    try:
        urllib.request.urlretrieve(url, local_path)
        print("Download complete!")
    except Exception as e:
        raise FileNotFoundError(f"Failed to automatically download MML2OMML.XSL. Error: {e}")

    return local_path


def add_equation(paragraph, latex):
    xslt_path = get_xslt_path()
    # Remove surrounding $...$
    if latex.startswith("$") and latex.endswith("$"):
        latex = latex[1:-1]

    # step 1: convert LaTex to MathML
    mathml_string = lmc.convert(latex)

    # step 2: Parse the MathML string into a lxml element tree
    # latex2mathml might not add the namespace required by word, so we insure it is there
    mathml_tree = etree.fromstring(mathml_string)

    # step 3: Load the Microsoft XSLT stylesheet
    try:
        xslt_tree = etree.parse(xslt_path)
    except OSError:
        raise FileNotFoundError(f"Could not find {xslt_path}. Please ensure the file exist.")

    transform = etree.XSLT(xslt_tree)

    # step 4: Transform MathML to OMML (Office Math ML)
    omml_tree = transform(mathml_tree)
    omml_element = omml_tree.getroot()

    # step 5: Append to paragraph
    paragraph._element.append(omml_element)


def add_parameters(paragraph, parameters):
    """convert latex to word paragraph"""
    for latex in parameters:
        if not isinstance(latex, str):
            latex = f"{latex:.4g}"
        if latex.startswith("$") and latex.endswith("$"):
            latex = latex[1:-1]
        if '_' in latex:
            base, sub = latex.split('_')
            if sub.startswith('{') and sub.endswith('}'):
                sub = sub[1:-1]
            # add base
            run = paragraph.add_run(base)
            run.font.name = "Times New Roman"
            # add sub
            run = paragraph.add_run(sub)
            run.font.name = "Times New Roman"
            run.font.subscript = True
        elif '^' in latex:
            base, sup = latex.split('^')
            if sup.startswith('{') and sup.endswith('}'):
                sup = sup[1:-1]
            # add base
            run = paragraph.add_run(base)
            run.font.name = "Times New Roman"
            # add sub
            run = paragraph.add_run(sup)
            run.font.name = "Times New Roman"
            run.font.superscript = True
        else:
            # normal text
            run = paragraph.add_run(latex)
            run.font.name = "Times New Roman"

        # add new line
        paragraph.add_run('\n')

        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER


def rotate_paragraph(cell: _Cell, ceneter=True,
                     direction: Literal['Normal', 'LeftRight', 'TopBottom', 'Rotated', 'BottomTop'] = 'BottomTop'):
    direction_dict = {
        'Normal': 'lrTb',
        'LeftRight': 'lrTb',
        'TopBottom': 'tbRl',
        'Rotated': 'btLr',
        'BottomTop': 'btLr',
    }

    direction = direction_dict.get(direction, 'btLr')

    tcPr = cell._tc.get_or_add_tcPr()

    text_direction = OxmlElement('w:textDirection')
    text_direction.set(qn('w:val'), direction)

    tcPr.append(text_direction)

    if ceneter:
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        for p in cell.paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
