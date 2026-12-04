"""Genera ejemplos/ejemplo.docx (con errores deliberados) para probar la herramienta."""
from docx import Document
d = Document()
d.add_heading("Resiliencia y rendimiento académico", 0)
d.add_heading("Introducción", 1)
p = d.add_paragraph("La resiliencia mejora el rendimiento ")
p.add_run("(Pérez & ").bold = True
p.add_run("Gómez, 2019). Según López y Ruiz (2020) el sueño es clave. Otro estudio (Martín 2021) lo confirma, igual que Vega et al (2017) y (Díaz, Ríos y Soto, 2018).")
t = d.add_table(rows=1, cols=1); t.rows[0].cells[0].text = "Tabla 1: ver (Pérez & Gómez, 2019)."
d.add_heading("Referencias", 1)
d.add_paragraph("Vega, A., Mora, L., & Sol, P. (2017) Efectos Del Estrés En Estudiantes Universitarios. Revista de Psicología, 12(3), 45-60. doi:10.1037/a0021524")
d.add_paragraph("Pérez, J., & Gómez, M. (2019). Resiliencia y rendimiento académico. Psicología Hoy, 5(1), 1-10. Recuperado de http://www.ejemplo.org/art.")
q = d.add_paragraph(); q.add_run("López, Carlos y Ruiz, Ana (2020). El sueño y el aprendizaje. ").italic = False
d.add_paragraph("Martín, R. (2020). Hábitos de estudio. Editorial Sol. https://www.ejemplo.org/libro")
d.add_heading("Anexo A", 1)
d.add_paragraph("Este texto no es una referencia.")
d.save("ejemplos/ejemplo.docx")
