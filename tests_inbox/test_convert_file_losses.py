import base64
import json
import os
import subprocess
import sys
import zipfile

import openpyxl
import pytest
from fpdf import FPDF
from openpyxl.chart import BarChart, Reference
from openpyxl.drawing.image import Image as XLImage

from test_convert_file import (
    LONG_PARAGRAPH,
    SCRIPT_PATH,
    SPECIAL_CHARS_TEXT,
    TEST_FILES_DIR,
    _assert_failed,
    _assert_ok,
    _make_docx,
    _make_pptx,
    _make_xlsx,
    _normalize_whitespace,
    _parse_response,
    _write_png,
)


def _assert_rejected(input_path, output_path):
    payload = _assert_failed(input_path, output_path)
    # evita falsos positivos si falla el corte de red antes de convertir
    assert 'cortar la red' not in payload['motivo'].lower(), f'fallo por corte de red: {payload}'
    return payload


def _write_notebook(path, cells):
    notebook = {
        'cells': cells,
        'metadata': {
            'kernelspec': {
                'display_name': 'Python 3',
                'language': 'python',
                'name': 'python3',
            },
            'language_info': {'name': 'python'},
        },
        'nbformat': 4,
        'nbformat_minor': 5,
    }
    path.write_text(json.dumps(notebook), encoding='utf-8')
    return path


def _make_fullpage_scan_pdf(path, pages, temp_dir):
    pdf = FPDF()
    pdf.set_auto_page_break(False)
    image_path = None

    for index, page in enumerate(pages):
        pdf.add_page()
        text = page.get('text', '')
        has_scan = page.get('scan', False)

        if has_scan:
            if image_path is None:
                image_path = _write_png(temp_dir / f'scan_img_{index}.png', width=200, height=280)

            # cubre mas de la mitad de la pagina A4 para simular un escaneo real
            pdf.image(str(image_path), x=10, y=10, w=190, h=270)

        if text:
            pdf.set_font('Helvetica', size=12)
            pdf.set_xy(15, 282 if has_scan else 15)
            pdf.multi_cell(0, 8, text)

    pdf.output(str(path))
    return path


def _escape_pdf_text(text):
    return text.replace('\\', '\\\\').replace('(', '\\(').replace(')', '\\)')


def _make_vector_form_pdf(path, first_page_lines, second_page_title):
    first_parts = ['BT', '/F1 12 Tf', '40 780 Td']

    for index, line in enumerate(first_page_lines):
        if index > 0:
            first_parts.append('0 -18 Td')

        first_parts.append(f'({_escape_pdf_text(line)}) Tj')

    first_parts.append('ET')
    page1_stream = '\n'.join(first_parts).encode('latin-1')
    page2_stream = (
        f'q /Fm1 Do Q\nBT /F1 18 Tf 40 700 Td ({_escape_pdf_text(second_page_title)}) Tj ET\n'
    ).encode('latin-1')
    form_stream = b'0.95 0.95 0.95 rg 0 0 595 842 re f\n'

    objects = [
        b'<< /Type /Catalog /Pages 2 0 R >>',
        b'<< /Type /Pages /Kids [3 0 R 5 0 R] /Count 2 >>',
        b'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 7 0 R >> >> /Contents 4 0 R >>',
        f'<< /Length {len(page1_stream)} >>\nstream\n'.encode('ascii') + page1_stream + b'\nendstream',
        b'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 7 0 R >> /XObject << /Fm1 8 0 R >> >> /Contents 6 0 R >>',
        f'<< /Length {len(page2_stream)} >>\nstream\n'.encode('ascii') + page2_stream + b'\nendstream',
        b'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
        f'<< /Type /XObject /Subtype /Form /BBox [0 0 595 842] /Length {len(form_stream)} >>\nstream\n'.encode('ascii') + form_stream + b'endstream',
    ]

    output = bytearray(b'%PDF-1.4\n')
    offsets = [0]

    for index, body in enumerate(objects, start=1):
        offsets.append(len(output))
        output.extend(f'{index} 0 obj\n'.encode('ascii'))
        output.extend(body)
        output.extend(b'\nendobj\n')

    xref_pos = len(output)
    output.extend(f'xref\n0 {len(offsets)}\n'.encode('ascii'))
    output.extend(b'0000000000 65535 f \n')

    for offset in offsets[1:]:
        output.extend(f'{offset:010d} 00000 n \n'.encode('ascii'))

    output.extend(
        f'trailer\n<< /Size {len(offsets)} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n'.encode('ascii')
    )
    path.write_bytes(bytes(output))
    return path


def _make_modified_msg(dest_path, old_entry, new_entry):
    raw = (TEST_FILES_DIR / 'test_outlook_msg.msg').read_bytes()
    old_bytes = old_entry.encode('utf-16le')
    new_bytes = new_entry.encode('utf-16le')
    assert len(old_bytes) == len(new_bytes)
    assert old_bytes in raw

    dest_path.write_bytes(raw.replace(old_bytes, new_bytes))
    return dest_path


# Planillas Excel con imagenes, graficos o celdas vacias

def test_rejects_xlsx_with_only_embedded_image(tmp_path):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = 'Captura'
    image_path = _write_png(tmp_path / 'captura.png')
    sheet.add_image(XLImage(str(image_path)), 'A1')
    source = tmp_path / 'captura.xlsx'
    workbook.save(str(source))

    payload = _assert_rejected(source, tmp_path / 'captura.md')

    assert 'sin texto' in payload['motivo'].lower()


def test_rejects_xlsx_with_chart_and_little_text(tmp_path):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = 'Grafico'
    sheet.append(['A', 1])
    sheet.append(['B', 2])

    chart = BarChart()
    data = Reference(sheet, min_col=2, min_row=1, max_row=2)
    chart.add_data(data)
    sheet.add_chart(chart, 'D2')

    source = tmp_path / 'grafico.xlsx'
    workbook.save(str(source))

    payload = _assert_rejected(source, tmp_path / 'grafico.md')

    assert 'sin texto' in payload['motivo'].lower()
    assert 'imagenes' in payload['motivo'].lower()


def test_rejects_xlsx_with_only_empty_cells(tmp_path):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = 'Vacia'
    source = tmp_path / 'vacia.xlsx'
    workbook.save(str(source))

    payload = _assert_rejected(source, tmp_path / 'vacia.md')

    assert 'sin texto' in payload['motivo'].lower()


def test_rejects_empty_xlsx_without_extension(tmp_path):
    source = _make_xlsx(tmp_path / 'vacio_sin_ext', [])

    payload = _assert_rejected(source, tmp_path / 'vacio_sin_ext.md')

    assert 'sin texto' in payload['motivo'].lower()


# PDF escaneado con numeros de pagina y PDF vectorial con Form XObject

def test_rejects_scanned_pdf_with_page_numbers_and_long_cover(tmp_path):
    cover_text = ' '.join([LONG_PARAGRAPH] * 4)
    pages = [{'text': cover_text, 'scan': False}]

    for number in range(2, 11):
        pages.append({'text': str(number), 'scan': True})

    source = _make_fullpage_scan_pdf(tmp_path / 'escaneo_numerado.pdf', pages, temp_dir=tmp_path)
    payload = _assert_rejected(source, tmp_path / 'escaneo_numerado.md')

    assert 'sin texto' in payload['motivo'].lower()


def test_accepts_vector_pdf_with_full_page_form_xobject_and_short_title(tmp_path):
    first_page_lines = [
        'Este documento vectorial tiene texto suficiente en la primera hoja',
        'para superar ampliamente el umbral minimo de cincuenta letras por',
        'pagina sin contener ninguna imagen incrustada en el archivo.',
    ]
    source = _make_vector_form_pdf(
        tmp_path / 'vectorial.pdf',
        first_page_lines,
        'Capitulo 2: Introduccion',
    )

    payload, markdown = _assert_ok(source, tmp_path / 'vectorial.md')

    assert payload['aviso'] is None
    normalized = _normalize_whitespace(markdown)
    assert 'Capitulo 2: Introduccion' in normalized


# Documentos Office sin extension y directorios media vacios

def test_rejects_docx_without_extension_when_mostly_images(tmp_path):
    source = _make_docx(tmp_path / 'docx', ['Foto 1'], image_count=5)

    payload = _assert_rejected(source, tmp_path / 'docx.md')

    assert 'imagenes' in payload['motivo'].lower()


def test_rejects_pptx_with_unknown_extension_when_mostly_images(tmp_path):
    source = _make_pptx(tmp_path / 'slides.bin', ['Foto 1'], image_count=2)

    payload = _assert_rejected(source, tmp_path / 'slides.md')

    assert 'imagenes' in payload['motivo'].lower()


def test_accepts_short_docx_with_empty_media_directory_entry(tmp_path):
    source = _make_docx(tmp_path / 'dir_media.docx', ['hola'], image_count=0)

    # algunos exportadores guardan la carpeta vacia word/media/ dentro del zip
    with zipfile.ZipFile(source, 'a') as archive:
        archive.writestr('word/media/', b'')

    payload, markdown = _assert_ok(source, tmp_path / 'dir_media.md')

    assert payload['aviso'] is None
    assert 'hola' in markdown.lower()


# Correos Outlook (.msg) sin cuerpo de texto plano o con adjuntos

def test_rejects_msg_without_plain_text_body(tmp_path):
    source = _make_modified_msg(
        tmp_path / 'solo_html.msg',
        '__substg1.0_1000001F',
        '__substg1.0_1013001F',
    )

    payload = _assert_rejected(source, tmp_path / 'solo_html.md')

    assert 'sin texto' in payload['motivo'].lower()


def test_rejects_msg_with_attachment(tmp_path):
    source = _make_modified_msg(
        tmp_path / 'con_adjunto.msg',
        '__recip_version1.0_#00000002',
        '__attach_version1.0_#0000000',
    )

    payload = _assert_rejected(source, tmp_path / 'con_adjunto.md')

    assert 'adjunto' in payload['motivo'].lower()


# Notebooks (.ipynb): salidas de texto, graficos y data nulo

def test_rejects_ipynb_with_only_empty_code_cell(tmp_path):
    source = _write_notebook(
        tmp_path / 'vacio.ipynb',
        [{'cell_type': 'code', 'execution_count': 1, 'metadata': {}, 'outputs': [], 'source': []}],
    )

    payload = _assert_rejected(source, tmp_path / 'vacio.md')

    assert 'sin texto' in payload['motivo'].lower()


def test_rejects_ipynb_with_image_output_and_little_text(tmp_path):
    source = _write_notebook(
        tmp_path / 'solo_grafico.ipynb',
        [
            {
                'cell_type': 'code',
                'execution_count': 1,
                'metadata': {},
                'outputs': [
                    {
                        'output_type': 'display_data',
                        'data': {'image/png': 'iVBORw0KGgo='},
                        'metadata': {},
                    }
                ],
                'source': ['plot()'],
            }
        ],
    )

    payload = _assert_rejected(source, tmp_path / 'solo_grafico.md')

    assert 'imagenes' in payload['motivo'].lower()


def test_ipynb_includes_text_outputs_in_markdown(tmp_path):
    source = _write_notebook(
        tmp_path / 'salidas.ipynb',
        [
            {
                'cell_type': 'code',
                'execution_count': 1,
                'metadata': {},
                'outputs': [
                    {
                        'output_type': 'stream',
                        'name': 'stdout',
                        'text': ['resultado importante: 42\n'],
                    },
                    {
                        'output_type': 'execute_result',
                        'execution_count': 1,
                        'data': {'text/plain': ['valor calculado: 99']},
                        'metadata': {},
                    },
                ],
                'source': [],
            }
        ],
    )

    payload, markdown = _assert_ok(source, tmp_path / 'salidas.md')

    assert payload['aviso'] is None
    assert 'resultado importante: 42' in markdown
    assert 'valor calculado: 99' in markdown


def test_ipynb_with_enough_text_and_image_output_succeeds_with_warning(tmp_path):
    source = _write_notebook(
        tmp_path / 'texto_y_grafico.ipynb',
        [
            {'cell_type': 'markdown', 'metadata': {}, 'source': [LONG_PARAGRAPH]},
            {
                'cell_type': 'code',
                'execution_count': 1,
                'metadata': {},
                'outputs': [
                    {
                        'output_type': 'display_data',
                        'data': {'image/png': 'iVBORw0KGgo='},
                        'metadata': {},
                    }
                ],
                'source': ['plot_result()'],
            },
        ],
    )

    payload, markdown = _assert_ok(source, tmp_path / 'texto_y_grafico.md')

    assert isinstance(payload['aviso'], str)
    assert '1' in payload['aviso']
    assert 'umbral minimo' in markdown


def test_accepts_ipynb_output_with_null_data(tmp_path):
    source = _write_notebook(
        tmp_path / 'data_nulo.ipynb',
        [
            {
                'cell_type': 'code',
                'execution_count': 1,
                'metadata': {},
                'outputs': [
                    {
                        'output_type': 'stream',
                        'name': 'stdout',
                        'data': None,
                        'text': 'salida valida con data nulo\n',
                    }
                ],
                'source': [],
            }
        ],
    )

    payload, markdown = _assert_ok(source, tmp_path / 'data_nulo.md')

    assert payload['aviso'] is None
    assert 'salida valida con data nulo' in markdown


# Codificaciones HTML, binarios disfrazados y texto que empieza con %PDF-

def test_converts_html_in_cp1252_with_late_special_characters(tmp_path):
    padding = '<p>linea de relleno ascii puro 0123456789</p>\n' * 1600
    assert len(padding.encode('ascii')) > 65536
    html = f'<!doctype html><html><body>{padding}<p>{SPECIAL_CHARS_TEXT}</p></body></html>'

    source = tmp_path / 'pagina_cp1252.html'
    source.write_bytes(html.encode('cp1252'))

    payload, markdown = _assert_ok(source, tmp_path / 'pagina_cp1252.md')

    assert payload['aviso'] is None
    assert SPECIAL_CHARS_TEXT in markdown
    assert '\ufffd' not in markdown
    assert '\u0144' not in markdown


def test_converts_html_declaring_another_encoding(tmp_path):
    # caracteres de iso-8859-2 que difieren de cp1252 y no son utf-8 valido
    latin2_text = '\u0141\u00f3d\u017a \u017c\u00f3\u0142\u0107'
    html = (
        '<!doctype html><html><head><meta charset="iso-8859-2"></head>'
        f'<body><p>{latin2_text}</p></body></html>'
    )

    source = tmp_path / 'pagina_latin2.html'
    source.write_bytes(html.encode('iso-8859-2'))

    payload, markdown = _assert_ok(source, tmp_path / 'pagina_latin2.md')

    assert payload['aviso'] is None
    assert latin2_text in markdown


@pytest.mark.parametrize('bom', [b'\xff\xfe', b'\xfe\xff'])
def test_rejects_unknown_binary_starting_with_utf16_bom(tmp_path, bom):
    source = tmp_path / 'raro.bin'
    source.write_bytes(bom + bytes(range(256)) * 4)

    _assert_rejected(source, tmp_path / 'raro.md')


@pytest.mark.parametrize('filename', ['basura.txt', 'basura.html', 'basura.json'])
def test_rejects_binary_disguised_with_text_extension(tmp_path, filename):
    source = tmp_path / filename
    source.write_bytes(b'\x00\x01\x02\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDRhello world\x00\xff')

    payload = _assert_rejected(source, tmp_path / 'basura.md')

    assert 'no es un texto' in payload['motivo'].lower()


def test_accepts_plain_text_starting_with_pdf_header(tmp_path):
    source = tmp_path / 'apunte.txt'
    source.write_text('%PDF-1.4 es la cabecera del formato PDF.\n', encoding='utf-8')

    payload, markdown = _assert_ok(source, tmp_path / 'apunte.md')

    assert payload['aviso'] is None
    assert '%PDF-1.4 es la cabecera del formato PDF.' in markdown


# Falla al cortar la red

def test_reports_json_error_when_cut_network_fails(tmp_path):
    hook_dir = tmp_path / 'hook'
    hook_dir.mkdir()
    (hook_dir / 'sitecustomize.py').write_text(
        'import errno\n'
        'import os\n'
        'def _fail_unshare(*args, **kwargs):\n'
        '    raise PermissionError(errno.EPERM, "Operation not permitted")\n'
        'os.unshare = _fail_unshare\n',
        encoding='utf-8',
    )

    source = tmp_path / 'nota.txt'
    source.write_text('texto que no debe convertirse sin cortar la red\n', encoding='utf-8')
    output = tmp_path / 'nota.md'

    env = dict(os.environ)
    existing_pythonpath = env.get('PYTHONPATH', '')
    env['PYTHONPATH'] = f'{hook_dir}{os.pathsep}{existing_pythonpath}' if existing_pythonpath else str(hook_dir)

    result = subprocess.run(
        [sys.executable, str(SCRIPT_PATH), str(source), str(output)],
        capture_output=True,
        text=True,
        encoding='utf-8',
        env=env,
        timeout=60,
    )
    payload = _parse_response(result)

    assert payload['ok'] is False
    assert 'red' in payload['motivo'].lower()
    assert not output.exists()


# PDF 100% ASCII sin extension, Excel con Unnamed: N y HTML con CHARSET en mayuscula

def _build_ascii_pdf(objects):
    output = bytearray(b'%PDF-1.4\n')
    offsets = [0]

    for index, body in enumerate(objects, start=1):
        offsets.append(len(output))
        output.extend(f'{index} 0 obj\n'.encode('ascii'))
        output.extend(body)
        output.extend(b'\nendobj\n')

    xref_pos = len(output)
    output.extend(f'xref\n0 {len(offsets)}\n'.encode('ascii'))
    output.extend(b'0000000000 65535 f \n')

    for offset in offsets[1:]:
        output.extend(f'{offset:010d} 00000 n \n'.encode('ascii'))

    output.extend(
        f'trailer\n<< /Size {len(offsets)} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n'.encode('ascii')
    )
    raw = bytes(output)
    assert raw.isascii()
    return raw


def _make_ascii_text_pdf(path, lines):
    parts = ['BT', '/F1 12 Tf', '40 780 Td']

    for index, line in enumerate(lines):
        if index > 0:
            parts.append('0 -18 Td')

        parts.append(f'({_escape_pdf_text(line)}) Tj')

    parts.append('ET')
    stream = '\n'.join(parts).encode('ascii')

    objects = [
        b'<< /Type /Catalog /Pages 2 0 R >>',
        b'<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
        b'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>',
        f'<< /Length {len(stream)} >>\nstream\n'.encode('ascii') + stream + b'\nendstream',
        b'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    ]
    path.write_bytes(_build_ascii_pdf(objects))
    return path


def _make_ascii_scan_pdf(path):
    pixels = bytes([180] * 16)
    image_stream = base64.a85encode(pixels, adobe=False) + b'~>'
    page_stream = b'q 595 0 0 842 0 0 cm /Im1 Do Q\n'

    objects = [
        b'<< /Type /Catalog /Pages 2 0 R >>',
        b'<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
        b'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /XObject << /Im1 5 0 R >> >> /Contents 4 0 R >>',
        f'<< /Length {len(page_stream)} >>\nstream\n'.encode('ascii') + page_stream + b'\nendstream',
        (
            f'<< /Type /XObject /Subtype /Image /Width 4 /Height 4 /ColorSpace /DeviceGray '
            f'/BitsPerComponent 8 /Filter /ASCII85Decode /Length {len(image_stream)} >>\nstream\n'
        ).encode('ascii') + image_stream + b'\nendstream',
    ]
    path.write_bytes(_build_ascii_pdf(objects))
    return path


def test_converts_ascii_pdf_without_extension_as_pdf(tmp_path):
    lines = [
        'Documento de prueba en formato PDF sin comprimir y solo caracteres ASCII.',
        'Contiene suficiente texto en la pagina para pasar la validacion normal.',
    ]
    source = _make_ascii_text_pdf(tmp_path / 'documento_ascii', lines)

    payload, markdown = _assert_ok(source, tmp_path / 'documento_ascii.md')

    assert payload['aviso'] is None
    normalized = _normalize_whitespace(markdown)
    assert 'Documento de prueba en formato PDF sin comprimir' in normalized
    assert 'suficiente texto en la pagina' in normalized
    assert '%PDF-' not in markdown
    assert 'endobj' not in markdown
    assert 'xref' not in markdown


def test_rejects_ascii_scanned_pdf_without_extension(tmp_path):
    source = _make_ascii_scan_pdf(tmp_path / 'escaneo')

    payload = _assert_rejected(source, tmp_path / 'escaneo.md')

    assert 'sin texto' in payload['motivo'].lower()


def test_rejects_xlsx_with_only_whitespace_and_unnamed_column(tmp_path):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = 'SoloGrafico'
    sheet['A2'] = ' '
    source = tmp_path / 'espacio.xlsx'
    workbook.save(str(source))

    payload = _assert_rejected(source, tmp_path / 'espacio.md')

    assert 'sin texto' in payload['motivo'].lower()


def test_rejects_xlsx_with_unnamed_columns_whitespace_and_image(tmp_path):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = 'SoloGrafico'

    for col in range(1, 9):
        sheet.cell(row=2, column=col, value=' ')

    image_path = _write_png(tmp_path / 'grafico.png')
    sheet.add_image(XLImage(str(image_path)), 'A1')

    source = tmp_path / 'columnas_espacio_img.xlsx'
    workbook.save(str(source))

    payload = _assert_rejected(source, tmp_path / 'columnas_espacio_img.md')

    assert 'sin texto' in payload['motivo'].lower()


def test_converts_html_declaring_uppercase_charset(tmp_path):
    polish_text = '\u0105\u0107\u0119'
    assert polish_text.encode('iso-8859-2') == b'\xb1\xe6\xea'
    html = (
        '<HTML><HEAD>'
        '<META HTTP-EQUIV="Content-Type" CONTENT="text/html; CHARSET=ISO-8859-2">'
        f'</HEAD><BODY><P>Texto de prueba {polish_text}</P></BODY></HTML>'
    )

    source = tmp_path / 'pagina_charset_mayus.html'
    source.write_bytes(html.encode('iso-8859-2'))

    payload, markdown = _assert_ok(source, tmp_path / 'pagina_charset_mayus.md')

    assert payload['aviso'] is None
    assert polish_text in markdown
