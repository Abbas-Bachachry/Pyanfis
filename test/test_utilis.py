from docx import Document
from docx.oxml import OxmlElement
import utilis as us
from lxml import etree


def test_subscript(paragraph):
    math_paragraph = OxmlElement("m:oMathPara")
    math_element = OxmlElement("m:oMath")

    us.add_subscript(math_element, "x", "i")

    # us.add_text(math_element, " + ")
    #
    # us.add_subscript(math_element, "Er", "0")

    math_paragraph.append(math_element)

    # _ = etree.tostring(
    #     math_paragraph,
    #     pretty_print=True,
    #     encoding='unicode'
    # )
    paragraph._p.append(math_paragraph)


def test_superscript(paragraph):
    math_paragraph = OxmlElement("m:oMathPara")
    math_element = OxmlElement("m:oMath")

    us.add_text(math_element, "E = m")

    us.add_superscript(math_element, "C", "2")

    math_paragraph.append(math_element)
    paragraph._p.append(math_paragraph)


def test_sup_and_sub(paragraph):
    # C_e^{n_F}
    math_paragraph = OxmlElement("m:oMathPara")
    math_element = OxmlElement("m:oMath")

    base = OxmlElement("m:e")
    us.add_subscript(base, "C", "e")
    expon = us.add_subscript(None, "n", "F")

    us.add_superscript(math_element, base, expon)

    math_paragraph.append(math_element)

    # _ = etree.tostring(
    #     math_paragraph,
    #     pretty_print=True,
    #     encoding='unicode'
    # )
    # print(_)

    paragraph._p.append(math_paragraph)


def test_fraction(paragraph):
    math_paragraph = OxmlElement("m:oMathPara")
    math_element = OxmlElement("m:oMath")

    us.add_text(math_element, "P = ")

    us.add_fraction(math_element, "F", "A")

    math_paragraph.append(math_element)
    paragraph._p.append(math_paragraph)


def test_mix(paragraph):
    # $q_e=\frac{C_e K_L q_m}{1 + K_L . C_e}$
    math_paragraph = OxmlElement("m:oMathPara")
    math_element = OxmlElement("m:oMath")

    us.add_subscript(math_element, "q", "e")
    us.add_text(math_element, "=")

    numerator = OxmlElement("m:e")
    us.add_subscript(numerator, "C", "e")
    us.add_text(numerator, " ")
    us.add_subscript(numerator, "K", "L")
    us.add_text(numerator, " ")
    us.add_subscript(numerator, "q", "m")

    denominator = OxmlElement("m:e")
    us.add_text(denominator, "1 + ")
    us.add_subscript(denominator, "K", "L")
    us.add_text(denominator, " ")
    us.add_subscript(denominator, "C", "e")

    us.add_fraction(math_element, numerator, denominator)

    math_paragraph.append(math_element)

    paragraph._p.append(math_paragraph)

def test_add_parameters(paragraph, parameters):
    us.add_parameters(paragraph, list(parameters) + ['R^2', 'SSE'])


def test_parse_latex(paragraph, equation):
    us.add_equation(paragraph, equation)


if __name__ == '__main__':
    document = Document()

    # test add_subscript
    document.add_paragraph("test add_subscript", "Heading 1")
    paragraph = document.add_paragraph()
    test_subscript(paragraph)

    # test add_superscript
    document.add_paragraph("test add_superscript", "Heading 1")
    paragraph = document.add_paragraph()
    test_superscript(paragraph)

    # test add_superscript
    document.add_paragraph("test add_sup_and_sub", "Heading 1")
    paragraph = document.add_paragraph()
    test_sup_and_sub(paragraph)

    # test add_fraction
    document.add_paragraph("test add_fraction", "Heading 1")
    paragraph = document.add_paragraph()
    test_fraction(paragraph)

    # test mix
    # $q_e=\frac{C_e K_L q_m}{1 + K_L . C_e}$
    document.add_paragraph("test test_mix", "Heading 1")
    paragraph = document.add_paragraph()
    test_mix(paragraph)

    # parse latex
    document.add_paragraph("test pars latex", "Heading 1")
    equation = 'x_i'
    document.add_paragraph("test 1", "Heading 2")
    paragraph = document.add_paragraph()
    test_parse_latex(paragraph, equation)
    equation = r'\frac{x}{y}'
    document.add_paragraph("test 2", "Heading 2")
    paragraph = document.add_paragraph()
    test_parse_latex(paragraph, equation)
    equation = r'\frac{x_i}{y_j}'
    document.add_paragraph("test 3", "Heading 2")
    paragraph = document.add_paragraph()
    test_parse_latex(paragraph, equation)

    equation = 'x^i'
    document.add_paragraph("test 4", "Heading 2")
    paragraph = document.add_paragraph()
    test_parse_latex(paragraph, equation)

    equation = '(K_T C_e)'
    document.add_paragraph("test 5", "Heading 2")
    paragraph = document.add_paragraph()
    test_parse_latex(paragraph, equation)

    equation = 'K_T^n'
    document.add_paragraph("test 6", "Heading 2")
    paragraph = document.add_paragraph()
    test_parse_latex(paragraph, equation)

    equation = '(K_T)^n'
    document.add_paragraph("test 7", "Heading 2")
    paragraph = document.add_paragraph()
    test_parse_latex(paragraph, equation)

    equation = 'x^{T}'
    document.add_paragraph("test 8", "Heading 2")
    paragraph = document.add_paragraph()
    test_parse_latex(paragraph, equation)

    equation = 'x^(n_T)'
    document.add_paragraph("test 9", "Heading 2")
    paragraph = document.add_paragraph()
    test_parse_latex(paragraph, equation)

    equation = '(K_T)^{n_T}'
    document.add_paragraph("test 10", "Heading 2")
    paragraph = document.add_paragraph()
    test_parse_latex(paragraph, equation)

    equation = r'$\frac{q_{mT} K_T C_e}{(1+(K_T C_e)^{n_T})^{1/n_T}}$'
    document.add_paragraph("test 11", "Heading 2")
    paragraph = document.add_paragraph()
    test_parse_latex(paragraph, equation)

    document.add_paragraph("test add_parameters", "Heading 1")
    paragraph = document.add_paragraph()
    test_add_parameters(paragraph, ("X_{ii}", "y^2"))

    # save document
    document.save("test_utilis.docx")
