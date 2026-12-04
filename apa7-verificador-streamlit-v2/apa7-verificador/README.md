# APA 7 Verificador

Revisa un documento académico según APA 7.ª edición y entrega (1) un informe donde **los errores se resaltan antes de corregirlos** y (2) una **copia en Word corregida** (`Documento_Corregido_APA7.docx`). El original nunca se modifica.

## Qué verifica
- Citas en el texto: coma antes del año, «y»/«&», «et al.», 3+ autores.
- Referencias: autores/iniciales, año y punto, mayúsculas del título, DOI como `https://doi.org/…`, URL, «Recuperado de», rangos de páginas (–), cursivas, orden alfabético.
- Concordancia cita ↔ referencia (en ambos sentidos).
- DOI vía Crossref (y doi.org para DOI fuera de Crossref): existencia y coincidencia de título, año y primer autor. URL: accesibilidad y mención del título.
- **Respaldo del contenido**: obtiene el resumen (Crossref/OpenAlex) o el texto de la página citada y compara con la frase del trabajo. Con clave de Anthropic, un modelo emite un veredicto (respalda / parcial / no respalda / no concluyente) basado solo en ese texto y se valida que el fragmento citado exista en la fuente. Sin clave, solo una heurística léxica que no confirma nada.

## Word corregido
Conserva portada, encabezados, tablas, imágenes y formato (solo se editan las citas/referencias afectadas, run a run). Aplica sangría francesa, orden alfabético e interlineado doble a las referencias. Lo que no puede corregirse con certeza se deja con su texto y una marca amarilla **[REVISIÓN MANUAL: motivo]**.

## Uso local
```bash
pip install -r requirements.txt
streamlit run app.py
# o por línea de comandos:
python apa7_checker.py mi_trabajo.docx --lang es --out-dir salida   # (ANTHROPIC_API_KEY opcional)
```

## Despliegue en streamlit.app
1. Suba el contenido de esta carpeta a un repositorio de GitHub (`app.py` en la raíz).
2. En https://share.streamlit.io: *Create app* → repo, rama `main`, archivo `app.py` → *Deploy*.
3. (Opcional) En *Settings → Secrets*: `ANTHROPIC_API_KEY = "sk-ant-..."`. Variable opcional `APA7_MAILTO` con su correo para Crossref.

## Límites honestos
- «La fuente respalda lo citado» solo se evalúa con el texto accesible (normalmente el resumen); el texto completo de artículos de pago no es accesible. La decisión final es suya.
- Libros, tesis y páginas web: las cursivas y algunos datos requieren revisión manual.
- Títulos en Title Case no se convierten automáticamente (riesgo de alterar nombres propios): se marcan.
- Algunos sitios bloquean la verificación automática y quedan marcados.
- Una referencia por párrafo; título «Referencias» en línea aparte. Con .txt/.md se crea un Word nuevo con el texto.
