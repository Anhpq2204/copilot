from docx2pdf import convert

input_docx = "output.docx"
output_pdf = "output.pdf"

convert(input_docx, output_pdf)

print("Done:", output_pdf)