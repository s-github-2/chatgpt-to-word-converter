
import latex2mathml.converter

latex_code = r"\begin{bmatrix}2\\3\end{bmatrix}"
mathml = latex2mathml.converter.convert(latex_code)
print("--- MathML for Approach 7 ---")
print(mathml)
