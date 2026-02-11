
import latex2mathml.converter

latex_code = r"\left[\begin{array}{c} 2 \\ 3 \end{array}\right]"
mathml = latex2mathml.converter.convert(latex_code)
print("--- MathML for Approach 8 ---")
print(mathml)
