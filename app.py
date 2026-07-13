import streamlit as st
import anthropic
import fitz  # PyMuPDF
import base64
import json
import re
import io
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

st.set_page_config(page_title="Tabla de Aforo: PDF → Excel", page_icon="📊", layout="centered")

st.title("📊 Tabla de Aforo: PDF → Excel")
st.caption("Subí un PDF de tabla de aforo INTI y descargá el Excel generado automáticamente.")

# API key: desde secrets de Streamlit Cloud, o ingresada manualmente
try:
    api_key = st.secrets["ANTHROPIC_API_KEY"]
    st.success("🔑 API key configurada", icon="✅")
except Exception:
    api_key = st.text_input("API Key de Anthropic", type="password",
                             help="Ingresá tu clave de API de Anthropic")

st.divider()

uploaded_file = st.file_uploader("Subí el PDF de la tabla de aforo", type=["pdf"])


def pdf_to_images_b64(pdf_bytes):
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    images = []
    for i in range(len(doc)):
        page = doc[i]
        pix = page.get_pixmap(matrix=fitz.Matrix(3, 3))
        images.append(base64.standard_b64encode(pix.tobytes("png")).decode("utf-8"))
    doc.close()
    return images


def extract_table_page(client, img_b64):
    prompt = """Esta imagen es una página de una tabla de aforo (calibración) de un tanque de almacenamiento.
La tabla tiene:
- Columna "mm": altura en milímetros (el punto es separador de miles, ej: 1.530 = 1530)
- 10 columnas numéricas rotuladas 0 al 9: volumen en dm³ con 3 decimales

Extraé TODOS los datos en este JSON exacto:
{
  "tank": "nombre del tanque si aparece en la página (ej: TK-88), o null",
  "certificate": "número y parcial del certificado si aparece, o null",
  "rows": [
    {"mm": 0, "values": [13.347, 13.393, 13.438, 13.484, 13.529, 13.575, 13.620, 13.666, 13.711, 13.757]},
    {"mm": 10, "values": [...]},
    ...
  ]
}

Reglas estrictas:
- Convertí mm a entero sin separador de miles: 1.530 → 1530
- Los dm³ son floats con exactamente 3 decimales
- Celdas vacías → null
- Incluí TODAS las filas, sin saltear ninguna
- Si la página no tiene tabla de datos (es portada, índice, etc.), devolvé {"rows": []}"""

    response = client.messages.create(
        model="claude-sonnet-5",
        max_tokens=8192,
        messages=[{
            "role": "user",
            "content": [
                {
                    "type": "image",
                    "source": {"type": "base64", "media_type": "image/png", "data": img_b64}
                },
                {"type": "text", "text": prompt}
            ]
        }]
    )

    text = next((b.text for b in response.content if hasattr(b, 'text')), "")
    match = re.search(r'\{[\s\S]*\}', text)
    if match:
        try:
            return json.loads(match.group())
        except json.JSONDecodeError:
            pass
    return {"rows": []}


def generate_excel(all_rows, tank_name="TK", certificate=""):
    wb = Workbook()
    ws = wb.active
    ws.title = tank_name[:31]  # Excel sheet name max 31 chars

    TITLE_FILL  = PatternFill("solid", fgColor="0D2A4A")
    HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
    ALT_FILL    = PatternFill("solid", fgColor="D6E4F0")
    WHITE_FILL  = PatternFill("solid", fgColor="FFFFFF")
    thin   = Side(style="thin", color="AAAAAA")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 14

    ws.merge_cells('A1:B1')
    c = ws['A1']
    c.value = f"TABLA DE AFORO — {tank_name}"
    c.font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    c.fill = TITLE_FILL
    c.alignment = center
    c.border = border
    ws.row_dimensions[1].height = 18

    ws.merge_cells('A2:B2')
    c = ws['A2']
    c.value = certificate
    c.font = Font(name="Arial", size=9, color="FFFFFF")
    c.fill = TITLE_FILL
    c.alignment = center
    c.border = border
    ws.row_dimensions[2].height = 14

    for col, hdr in enumerate(['mm', 'dm³'], start=1):
        c = ws.cell(row=3, column=col, value=hdr)
        c.font = Font(name="Arial", size=9, bold=True, color="FFFFFF")
        c.fill = HEADER_FILL
        c.alignment = center
        c.border = border
    ws.row_dimensions[3].height = 14

    data_font = Font(name="Arial", size=9)
    for i, (mm, dm3) in enumerate(all_rows):
        row = i + 4
        fill = ALT_FILL if (mm // 10) % 2 == 1 else WHITE_FILL

        ca = ws.cell(row=row, column=1, value=mm)
        ca.font = data_font; ca.fill = fill; ca.alignment = center
        ca.border = border; ca.number_format = '#,##0'

        cb = ws.cell(row=row, column=2, value=dm3)
        cb.font = data_font; cb.fill = fill; cb.alignment = center
        cb.border = border; cb.number_format = '#,##0.000'

    ws.freeze_panes = 'A4'

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


if uploaded_file and api_key:
    if st.button("🔄 Convertir a Excel", type="primary", use_container_width=True):
        try:
            client = anthropic.Anthropic(api_key=api_key)
            pdf_bytes = uploaded_file.read()

            with st.status("Procesando PDF...", expanded=True) as status:
                st.write("📄 Renderizando páginas...")
                images = pdf_to_images_b64(pdf_bytes)
                n_pages = len(images)
                st.write(f"✅ {n_pages} páginas encontradas")

                all_rows = []
                tank_name = uploaded_file.name.replace(".pdf", "").replace(".PDF", "")
                certificate = ""
                progress = st.progress(0)

                for i, img_b64 in enumerate(images):
                    st.write(f"🔍 Leyendo página {i + 1} de {n_pages}...")
                    result = extract_table_page(client, img_b64)

                    if result.get("tank"):
                        tank_name = result["tank"]
                    if result.get("certificate") and not certificate:
                        certificate = result["certificate"]

                    for row_data in result.get("rows", []):
                        mm_base = row_data["mm"]
                        for col_idx, val in enumerate(row_data["values"]):
                            if val is not None:
                                all_rows.append((mm_base + col_idx, val))

                    progress.progress((i + 1) / n_pages)

                status.update(label="✅ ¡Listo!", state="complete")

            if all_rows:
                st.success(
                    f"**{len(all_rows):,} puntos extraídos** | "
                    f"mm {all_rows[0][0]:,} → {all_rows[-1][0]:,} | "
                    f"dm³ {all_rows[0][1]:.3f} → {all_rows[-1][1]:.3f}"
                )
                excel_data = generate_excel(all_rows, tank_name, certificate)
                filename = f"{tank_name}_Tabla_Llenado.xlsx".replace(" ", "_")

                st.download_button(
                    label="⬇️ Descargar Excel",
                    data=excel_data,
                    file_name=filename,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    type="primary"
                )
            else:
                st.error("No se encontraron datos de tabla en el PDF. Verificá que sea un PDF de tabla de aforo INTI.")

        except anthropic.AuthenticationError:
            st.error("❌ API key incorrecta. Verificá tu clave de Anthropic.")
        except Exception as e:
            st.error(f"❌ Error inesperado: {e}")

elif uploaded_file and not api_key:
    st.warning("⚠️ Ingresá tu API key de Anthropic para continuar.")
elif not uploaded_file and api_key:
    st.info("📂 Subí un PDF para continuar.")
else:
    st.info("👆 Ingresá tu API key y subí un PDF para comenzar.")
