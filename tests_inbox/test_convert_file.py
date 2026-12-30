import hashlib
import http.server
import io
import json
import re
import shutil
import subprocess
import sys
import threading
import zipfile
from pathlib import Path

import openpyxl
import pytest
from docx import Document
from fpdf import FPDF
from PIL import Image
from pptx import Presentation
from pptx.util import Inches


REPO_ROOT = Path(__file__).resolve().parents[1]
SCRIPT_PATH = REPO_ROOT / 'convert_file.py'
TEST_FILES_DIR = REPO_ROOT / 'packages' / 'markitdown' / 'tests' / 'test_files'

SPECIAL_CHARS_TEXT = 'año, coraz\u00f3n, ñand\u00fa'
LONG_PARAGRAPH = 'Este documento de prueba contiene suficiente texto descriptivo para superar ampliamente el umbral minimo de cincuenta letras por pagina o por imagen en cualquier validacion de contenido del conversor.'


def _run_convert(input_path, output_path):
    return subprocess.run(
        [sys.executable, str(SCRIPT_PATH), str(input_path), str(output_path)],
        capture_output=True,
        text=True,
        encoding='utf-8',
        timeout=60,
    )


def _parse_response(result):
    assert result.returncode == 0, f'codigo de salida inesperado {result.returncode}; stderr: {result.stderr!r}; stdout: {result.stdout!r}'

    non_empty_lines = [line for line in result.stdout.splitlines() if line.strip()]
    assert non_empty_lines, f'stdout vacio; stderr: {result.stderr!r}'

    payload = json.loads(non_empty_lines[-1])
    assert isinstance(payload, dict)
    assert isinstance(payload.get('ok'), bool)
    return payload


def _assert_ok(input_path, output_path):
    result = _run_convert(input_path, output_path)
    payload = _parse_response(result)

    assert payload['ok'] is True, f'esperabamos ok=true y vino: {payload}'
    assert 'aviso' in payload
    assert payload['aviso'] is None or isinstance(payload['aviso'], str)
    assert output_path.exists()

    markdown = output_path.read_text(encoding='utf-8')
    return payload, markdown


def _assert_failed(input_path, output_path, expect_output_missing=True):
    result = _run_convert(input_path, output_path)
    payload = _parse_response(result)

    assert payload['ok'] is False, f'esperabamos ok=false y vino: {payload}'
    assert isinstance(payload.get('motivo'), str)
    assert payload['motivo'].strip() != ''

    if expect_output_missing:
        assert not output_path.exists()

    return payload


def _sha256(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _normalize_whitespace(text):
    return re.sub(r'\s+', ' ', text)


def _make_png_bytes(width=120, height=120, color=(40, 110, 190)):
    buffer = io.BytesIO()
    Image.new('RGB', (width, height), color=color).save(buffer, format='PNG')
    return buffer.getvalue()


def _write_png(path, width=120, height=120):
    path.write_bytes(_make_png_bytes(width=width, height=height))
    return path


def _make_pdf(path, pages, password=None, temp_dir=None):
    pdf = FPDF()

    if password is not None:
        pdf.set_encryption(owner_password='owner_secret', user_password=password)

    image_path = None

    for index, page in enumerate(pages):
        pdf.add_page()
        text = page.get('text', '')
        has_image = page.get('image', False)

        if text:
            pdf.set_font('Helvetica', size=12)
            pdf.multi_cell(0, 8, text)

        if has_image:
            if image_path is None:
                base_dir = temp_dir if temp_dir is not None else path.parent
                image_path = _write_png(base_dir / f'pdf_img_{index}.png')

            pdf.image(str(image_path), x=20, y=30, w=80)

    pdf.output(str(path))
    return path


def _make_docx(path, paragraphs, image_count=0):
    document = Document()

    for text in paragraphs:
        document.add_paragraph(text)

    if image_count > 0:
        png_bytes = _make_png_bytes()

        for _ in range(image_count):
            document.add_picture(io.BytesIO(png_bytes))

    document.save(str(path))
    return path


def _make_pptx(path, slide_texts, image_count=0):
    presentation = Presentation()
    blank_layout = presentation.slide_layouts[6]
    png_bytes = _make_png_bytes() if image_count > 0 else None
    total_slides = max(len(slide_texts), image_count, 1)

    for index in range(total_slides):
        slide = presentation.slides.add_slide(blank_layout)

        if index < len(slide_texts) and slide_texts[index]:
            text_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(8), Inches(2))
            text_box.text_frame.text = slide_texts[index]

        if index < image_count:
            slide.shapes.add_picture(io.BytesIO(png_bytes), Inches(1), Inches(3), width=Inches(2))

    presentation.save(str(path))
    return path


def _make_xlsx(path, rows):
    workbook = openpyxl.Workbook()
    sheet = workbook.active

    for row in rows:
        sheet.append(row)

    workbook.save(str(path))
    return path


def _make_encrypted_zip(zip_path, source_file, password):
    zip_binary = shutil.which('zip')
    assert zip_binary is not None, 'falta el binario zip del sistema para armar el zip con contraseña'

    subprocess.run(
        [zip_binary, '-q', '-j', '-P', password, str(zip_path), str(source_file)],
        check=True,
    )
    return zip_path


def _make_docx_with_external_image(dest_path, image_url):
    source_docx = TEST_FILES_DIR / 'rlink.docx'

    with zipfile.ZipFile(source_docx, 'r') as src, zipfile.ZipFile(dest_path, 'w') as dst:
        for info in src.infolist():
            data = src.read(info.filename)

            if info.filename == 'word/_rels/document.xml.rels':
                xml_text = data.decode('utf-8')
                assert 'file:///tmp/test_rlink.txt' in xml_text
                data = xml_text.replace('file:///tmp/test_rlink.txt', image_url).encode('utf-8')
            elif info.filename == 'word/document.xml':
                xml_text = data.decode('utf-8')
                # agregamos texto largo para que no se rechace por pocas letras antes de procesar la imagen
                data = xml_text.replace('Testing Linked Images', LONG_PARAGRAPH).encode('utf-8')

            dst.writestr(info, data)

    return dest_path


class _LocalHttpServer:

    def __init__(self):
        '''
        Levanta un servidor HTTP local en un puerto libre y registra cada pedido recibido.
        '''
        self.requests = []
        self._server = None
        self._thread = None
        self.port = None


    def __enter__(self):
        recorded = self.requests
        pixel_png = _make_png_bytes(width=1, height=1)

        class _RecordingHandler(http.server.BaseHTTPRequestHandler):

            def _record_and_reply(self):
                recorded.append((self.command, self.path))
                self.send_response(200)
                self.send_header('Content-Type', 'image/png')
                self.send_header('Content-Length', str(len(pixel_png)))
                self.end_headers()

                if self.command != 'HEAD':
                    self.wfile.write(pixel_png)


            def do_GET(self):
                self._record_and_reply()


            def do_HEAD(self):
                self._record_and_reply()


            def do_POST(self):
                self._record_and_reply()


            def log_message(self, format, *args):
                return


        self._server = http.server.ThreadingHTTPServer(('127.0.0.1', 0), _RecordingHandler)
        self.port = self._server.server_address[1]
        self._thread = threading.Thread(target=self._server.serve_forever, daemon=True)
        self._thread.start()
        return self


    def __exit__(self, exc_type, exc_val, exc_tb):
        if self._server is not None:
            self._server.shutdown()
            self._server.server_close()

        if self._thread is not None:
            self._thread.join(timeout=5)


# Interfaz basica y resguardo de archivos

def test_input_is_never_modified_on_success(tmp_path):
    source = tmp_path / 'sample.txt'
    source.write_text('contenido original intacto\n', encoding='utf-8')
    digest_before = _sha256(source)
    output = tmp_path / 'out.md'

    _assert_ok(source, output)

    assert source.exists()
    assert _sha256(source) == digest_before


def test_input_is_never_modified_on_failure(tmp_path):
    source = tmp_path / 'broken.pdf'
    source.write_bytes(b'basura que no es un pdf valido')
    digest_before = _sha256(source)
    output = tmp_path / 'out.md'

    _assert_failed(source, output)

    assert source.exists()
    assert _sha256(source) == digest_before


def test_existing_output_is_not_overwritten(tmp_path):
    source = tmp_path / 'note.txt'
    source.write_text('texto nuevo que no debe pisar la salida\n', encoding='utf-8')
    output = tmp_path / 'existing.md'
    previous_content = 'contenido previo protegido\n'
    output.write_text(previous_content, encoding='utf-8')

    _assert_failed(source, output, expect_output_missing=False)

    assert output.read_text(encoding='utf-8') == previous_content


def test_missing_input_returns_error(tmp_path):
    missing = tmp_path / 'does_not_exist.txt'
    output = tmp_path / 'out.md'

    _assert_failed(missing, output)


# Formatos soportados, extensiones en mayuscula y nombres especiales

@pytest.mark.parametrize(
    'fixture_name, expected_fragment',
    [
        ('test.pdf', 'Introduction'),
        ('test.docx', ''),
        ('test.pptx', ''),
        ('test.xlsx', 'Alpha'),
        ('test.xls', ''),
        ('test.epub', ''),
        ('test_outlook_msg.msg', ''),
        ('test_blog.html', ''),
        ('test_notebook.ipynb', 'markitdown'),
        ('test.json', 'string_value'),
        ('test_rss.xml', ''),
    ],
)
def test_converts_repo_supported_formats(tmp_path, fixture_name, expected_fragment):
    source = TEST_FILES_DIR / fixture_name
    assert source.exists()
    output = tmp_path / f'{source.stem}.md'

    _, markdown = _assert_ok(source, output)

    assert markdown.strip() != ''

    if expected_fragment:
        assert expected_fragment in markdown


def test_converts_csv(tmp_path):
    csv_file = tmp_path / 'table.csv'
    csv_file.write_text('producto,precio\nmanzana,150\npera,200\n', encoding='utf-8')
    csv_out = tmp_path / 'table.md'

    _, csv_md = _assert_ok(csv_file, csv_out)

    assert 'manzana' in csv_md
    assert '200' in csv_md


def test_converts_plain_text(tmp_path):
    txt_file = tmp_path / 'notes.txt'
    txt_file.write_text('apunte simple de texto plano\n', encoding='utf-8')
    txt_out = tmp_path / 'notes.md'

    _, txt_md = _assert_ok(txt_file, txt_out)

    assert 'apunte simple de texto plano' in txt_md


@pytest.mark.parametrize(
    'source_name, upper_name',
    [
        ('test.pdf', 'DOCUMENTO.PDF'),
        ('test.docx', 'INFORME.DOCX'),
        ('test.xlsx', 'PLANILLA.XLSX'),
    ],
)
def test_converts_uppercase_extensions(tmp_path, source_name, upper_name):
    source = tmp_path / upper_name
    shutil.copy2(TEST_FILES_DIR / source_name, source)
    output = tmp_path / 'out.md'

    _, markdown = _assert_ok(source, output)

    assert markdown.strip() != ''


def test_converts_uppercase_txt_extension(tmp_path):
    source = tmp_path / 'LEEME.TXT'
    source.write_text('texto con extension en mayuscula\n', encoding='utf-8')
    output = tmp_path / 'out.md'

    _, markdown = _assert_ok(source, output)

    assert 'texto con extension en mayuscula' in markdown


def test_converts_filename_with_spaces_enye_and_accents(tmp_path):
    # usamos escapes unicode para las tildes en los datos de prueba
    tricky_name = 'informe año 2026 evaluaci\u00f3n r\u00e1pida.txt'
    source = tmp_path / tricky_name
    source.write_text('contenido desde archivo con nombre especial\n', encoding='utf-8')
    output = tmp_path / 'salida año evaluaci\u00f3n.md'

    _, markdown = _assert_ok(source, output)

    assert 'contenido desde archivo con nombre especial' in markdown


# Codificacion UTF-8 y cp1252

def test_utf8_and_cp1252_produce_identical_special_characters(tmp_path):
    utf8_file = tmp_path / 'utf8.txt'
    cp1252_file = tmp_path / 'cp1252.txt'
    utf8_file.write_bytes(SPECIAL_CHARS_TEXT.encode('utf-8'))
    cp1252_file.write_bytes(SPECIAL_CHARS_TEXT.encode('cp1252'))

    _, utf8_md = _assert_ok(utf8_file, tmp_path / 'utf8.md')
    _, cp1252_md = _assert_ok(cp1252_file, tmp_path / 'cp1252.md')

    assert SPECIAL_CHARS_TEXT in utf8_md
    assert SPECIAL_CHARS_TEXT in cp1252_md
    assert '\ufffd' not in utf8_md
    assert '\ufffd' not in cp1252_md
    assert utf8_md.strip() == cp1252_md.strip()


def test_late_special_characters_after_10kb_in_utf8_and_cp1252(tmp_path):
    ascii_prefix = 'linea de relleno ascii puro 0123456789\n' * 350
    assert len(ascii_prefix.encode('ascii')) > 10240
    full_text = ascii_prefix + SPECIAL_CHARS_TEXT + '\n'

    utf8_file = tmp_path / 'late_utf8.txt'
    cp1252_file = tmp_path / 'late_cp1252.txt'
    utf8_file.write_bytes(full_text.encode('utf-8'))
    cp1252_file.write_bytes(full_text.encode('cp1252'))

    _, utf8_md = _assert_ok(utf8_file, tmp_path / 'late_utf8.md')
    _, cp1252_md = _assert_ok(cp1252_file, tmp_path / 'late_cp1252.md')

    assert SPECIAL_CHARS_TEXT in utf8_md
    assert SPECIAL_CHARS_TEXT in cp1252_md
    assert '\ufffd' not in utf8_md
    assert '\ufffd' not in cp1252_md
    assert utf8_md.strip() == cp1252_md.strip()


# Archivos que deben rechazarse

@pytest.mark.parametrize('filename', ['empty.txt', 'empty.pdf', 'empty.docx'])
def test_rejects_empty_files(tmp_path, filename):
    source = tmp_path / filename
    source.write_bytes(b'')
    output = tmp_path / 'out.md'

    _assert_failed(source, output)


def test_rejects_corrupt_pdf(tmp_path):
    source = tmp_path / 'garbage.pdf'
    source.write_bytes(b'esto no es un archivo pdf real %%%% 0000')
    output = tmp_path / 'out.md'

    _assert_failed(source, output)


def test_rejects_truncated_docx(tmp_path):
    raw = (TEST_FILES_DIR / 'test.docx').read_bytes()
    source = tmp_path / 'half.docx'
    source.write_bytes(raw[: len(raw) // 2])
    output = tmp_path / 'out.md'

    _assert_failed(source, output)


def test_rejects_encrypted_pdf(tmp_path):
    source = _make_pdf(
        tmp_path / 'locked.pdf',
        [{'text': LONG_PARAGRAPH}],
        password='clave_secreta',
    )
    output = tmp_path / 'out.md'

    _assert_failed(source, output)


def test_rejects_random_binary_file(tmp_path):
    _assert_failed(TEST_FILES_DIR / 'random.bin', tmp_path / 'bin.md')


def test_rejects_unknown_binary_extension(tmp_path):
    unknown = tmp_path / 'payload.xyz'
    unknown.write_bytes(bytes(range(256)) * 4)

    _assert_failed(unknown, tmp_path / 'xyz.md')


def test_rejects_jpg_image(tmp_path):
    _assert_failed(TEST_FILES_DIR / 'test.jpg', tmp_path / 'jpg.md')


def test_rejects_png_image(tmp_path):
    png_file = _write_png(tmp_path / 'picture.png')

    _assert_failed(png_file, tmp_path / 'png.md')


@pytest.mark.parametrize('audio_name', ['test.mp3', 'test.wav', 'test.m4a'])
def test_rejects_audio_files(tmp_path, audio_name):
    source = TEST_FILES_DIR / audio_name
    assert source.exists()
    output = tmp_path / f'{source.stem}.md'

    _assert_failed(source, output)


@pytest.mark.parametrize(
    'filename, content',
    [
        (
            'doc.rtf',
            r'{\rtf1\ansi\deff0 {\fonttbl {\f0 Times New Roman;}} \f0\fs40 Hola mundo en rtf}',
        ),
        (
            'mail.eml',
            'From: sender@example.com\r\nTo: reader@example.com\r\nSubject: Prueba\r\n'
            'MIME-Version: 1.0\r\nContent-Type: text/plain; charset="utf-8"\r\n\r\n'
            'Cuerpo de prueba del mensaje\r\n',
        ),
        (
            'vector.svg',
            '<svg xmlns="http://www.w3.org/2000/svg" width="100" height="100">'
            '<circle cx="50" cy="50" r="40" /><text x="10" y="20">Hola</text></svg>',
        ),
    ],
)
def test_rejects_untranslated_markup_text_formats(tmp_path, filename, content):
    source = tmp_path / filename
    source.write_text(content, encoding='utf-8')
    output = tmp_path / 'out.md'

    _assert_failed(source, output)


# Reglas especificas para PDF

def test_rejects_fully_scanned_pdf_with_sin_texto_reason(tmp_path):
    source = _make_pdf(tmp_path / 'scan.pdf', [{'image': True}], temp_dir=tmp_path)
    output = tmp_path / 'scan.md'

    payload = _assert_failed(source, output)

    assert 'sin texto' in payload['motivo'].lower()


def test_rejects_pdf_with_ten_percent_pages_without_text(tmp_path):
    pages = [{'text': f'Pagina {index}. {LONG_PARAGRAPH}'} for index in range(1, 11)]
    pages[3] = {'image': True}
    source = _make_pdf(tmp_path / 'ten_percent.pdf', pages, temp_dir=tmp_path)
    output = tmp_path / 'ten_percent.md'

    payload = _assert_failed(source, output)

    assert 'sin texto' in payload['motivo'].lower()


def test_warns_with_page_number_when_under_ten_percent_pages_lack_text(tmp_path):
    pages = [{'text': f'Pagina {index}. {LONG_PARAGRAPH}'} for index in range(1, 21)]
    # elegimos la pagina 12 para distinguir el numero de pagina del conteo de 1 pagina afectada
    pages[11] = {'image': True}
    source = _make_pdf(tmp_path / 'one_of_twenty.pdf', pages, temp_dir=tmp_path)
    output = tmp_path / 'one_of_twenty.md'

    payload, markdown = _assert_ok(source, output)

    assert isinstance(payload['aviso'], str)
    assert re.search(r'\b12\b', payload['aviso']) is not None
    assert 'Pagina 1.' in _normalize_whitespace(markdown)


def test_ignores_completely_blank_pdf_page(tmp_path):
    pages = [
        {'text': f'Seccion inicial. {LONG_PARAGRAPH}'},
        {},
        {'text': f'Seccion intermedia. {LONG_PARAGRAPH}'},
        {'text': f'Seccion final. {LONG_PARAGRAPH}'},
    ]
    source = _make_pdf(tmp_path / 'with_blank.pdf', pages, temp_dir=tmp_path)
    output = tmp_path / 'with_blank.md'

    payload, markdown = _assert_ok(source, output)

    assert payload['aviso'] is None
    normalized = _normalize_whitespace(markdown)
    assert 'Seccion inicial.' in normalized
    assert 'Seccion final.' in normalized


def test_rejects_pdf_below_fifty_letters_per_page_average(tmp_path):
    pages = [
        {'text': 'Texto muy breve'},
        {'text': 'Otra linea corta'},
        {'text': 'Resumen chico'},
    ]
    source = _make_pdf(tmp_path / 'too_short.pdf', pages, temp_dir=tmp_path)
    output = tmp_path / 'too_short.md'

    _assert_failed(source, output)


def test_accepts_pdf_above_fifty_letters_per_page_average(tmp_path):
    pages = [
        {'text': f'Primera hoja valida. {LONG_PARAGRAPH}'},
        {'text': f'Segunda hoja valida. {LONG_PARAGRAPH}'},
    ]
    source = _make_pdf(tmp_path / 'enough_text.pdf', pages, temp_dir=tmp_path)
    output = tmp_path / 'enough_text.md'

    payload, markdown = _assert_ok(source, output)

    assert payload['aviso'] is None
    assert 'Primera hoja valida.' in _normalize_whitespace(markdown)


# Reglas de imagenes y texto en docx, pptx y xlsx

def test_rejects_docx_with_image_and_too_little_text(tmp_path):
    source = _make_docx(tmp_path / 'img_short.docx', ['Ver foto'], image_count=1)
    output = tmp_path / 'out.md'

    _assert_failed(source, output)


def test_rejects_docx_with_multiple_images_below_fifty_letters_per_image(tmp_path):
    # supera 50 letras totales pero queda debajo de 50 letras por cada imagen
    text = 'Este parrafo tiene unas sesenta letras en total para dos fotos juntas.'
    source = _make_docx(tmp_path / 'two_imgs.docx', [text], image_count=2)
    output = tmp_path / 'out.md'

    _assert_failed(source, output)


def test_accepts_docx_with_image_and_enough_text(tmp_path):
    source = _make_docx(tmp_path / 'img_ok.docx', [LONG_PARAGRAPH], image_count=1)
    output = tmp_path / 'out.md'

    _, markdown = _assert_ok(source, output)

    assert 'umbral minimo' in markdown


def test_rejects_pptx_with_image_and_too_little_text(tmp_path):
    source = _make_pptx(tmp_path / 'img_short.pptx', ['Ver foto'], image_count=1)
    output = tmp_path / 'out.md'

    _assert_failed(source, output)


def test_rejects_pptx_with_multiple_images_below_fifty_letters_per_image(tmp_path):
    text = 'Este parrafo tiene unas sesenta letras en total para dos fotos juntas.'
    source = _make_pptx(tmp_path / 'two_imgs.pptx', [text, ''], image_count=2)
    output = tmp_path / 'out.md'

    _assert_failed(source, output)


def test_accepts_pptx_with_image_and_enough_text(tmp_path):
    source = _make_pptx(tmp_path / 'img_ok.pptx', [LONG_PARAGRAPH], image_count=1)
    output = tmp_path / 'out.md'

    _, markdown = _assert_ok(source, output)

    assert 'umbral minimo' in markdown


def test_accepts_short_docx_without_images(tmp_path):
    source = _make_docx(tmp_path / 'hola.docx', ['hola'], image_count=0)
    output = tmp_path / 'out.md'

    payload, markdown = _assert_ok(source, output)

    assert payload['aviso'] is None
    assert 'hola' in markdown.lower()


def test_accepts_short_xlsx_without_images(tmp_path):
    source = _make_xlsx(tmp_path / 'hola.xlsx', [['hola']])
    output = tmp_path / 'out.md'

    payload, markdown = _assert_ok(source, output)

    assert payload['aviso'] is None
    assert 'hola' in markdown.lower()


# Archivos ZIP

def test_converts_zip_with_supported_files_and_ignores_folders_and_macosx(tmp_path):
    docx_file = _make_docx(tmp_path / 'resumen.docx', ['contenido del documento interno'])
    zip_path = tmp_path / 'bundle.zip'

    with zipfile.ZipFile(zip_path, 'w') as archive:
        archive.writestr('carpeta/', b'')
        archive.writestr('carpeta_vacia/', b'')
        archive.writestr('nota.txt', 'primer texto dentro del zip\n')
        archive.write(docx_file, arcname='carpeta/resumen.docx')
        archive.writestr('datos.csv', 'clave,valor\nalpha,99\n')
        archive.writestr('__MACOSX/', b'')
        archive.writestr('__MACOSX/._nota.txt', b'\x00\x05\x16\x07basura_macos')
        archive.writestr('__MACOSX/._foto.png', _make_png_bytes())

    output = tmp_path / 'bundle.md'
    _, markdown = _assert_ok(zip_path, output)

    assert 'nota.txt' in markdown
    assert 'primer texto dentro del zip' in markdown
    assert 'resumen.docx' in markdown
    assert 'contenido del documento interno' in markdown
    assert 'datos.csv' in markdown
    assert 'alpha' in markdown


@pytest.mark.parametrize('failing_kind', ['image', 'audio', 'scanned_pdf', 'nested_zip'])
def test_rejects_zip_when_single_entry_fails_and_names_it(tmp_path, failing_kind):
    zip_path = tmp_path / f'fail_{failing_kind}.zip'

    if failing_kind == 'image':
        failing_name = 'foto_fallida.png'
        failing_bytes = _make_png_bytes()
    elif failing_kind == 'audio':
        failing_name = 'clip_audio.mp3'
        failing_bytes = (TEST_FILES_DIR / 'test.mp3').read_bytes()
    elif failing_kind == 'scanned_pdf':
        failing_name = 'escaneado.pdf'
        scan_path = _make_pdf(tmp_path / failing_name, [{'image': True}], temp_dir=tmp_path)
        failing_bytes = scan_path.read_bytes()
    else:
        failing_name = 'anidado.zip'
        nested_path = tmp_path / failing_name

        with zipfile.ZipFile(nested_path, 'w') as nested:
            nested.writestr('adentro.txt', 'texto en zip anidado\n')

        failing_bytes = nested_path.read_bytes()

    with zipfile.ZipFile(zip_path, 'w') as archive:
        archive.writestr('bueno.txt', 'archivo valido dentro del zip\n')
        archive.writestr(failing_name, failing_bytes)

    output = tmp_path / f'fail_{failing_kind}.md'
    payload = _assert_failed(zip_path, output)

    assert failing_name in payload['motivo']


def test_rejects_empty_zip(tmp_path):
    zip_path = tmp_path / 'empty.zip'

    with zipfile.ZipFile(zip_path, 'w'):
        pass

    _assert_failed(zip_path, tmp_path / 'empty.md')


def test_rejects_zip_with_only_folders_and_macosx(tmp_path):
    zip_path = tmp_path / 'only_meta.zip'

    with zipfile.ZipFile(zip_path, 'w') as archive:
        archive.writestr('solo_carpeta/', b'')
        archive.writestr('__MACOSX/', b'')
        archive.writestr('__MACOSX/._fantasma.txt', b'\x00\x05\x16\x07')

    _assert_failed(zip_path, tmp_path / 'only_meta.md')


def test_rejects_encrypted_zip(tmp_path):
    inner = tmp_path / 'secreto.txt'
    inner.write_text('texto protegido por contraseña\n', encoding='utf-8')
    zip_path = _make_encrypted_zip(tmp_path / 'locked.zip', inner, 'clave123')

    _assert_failed(zip_path, tmp_path / 'locked.md')


# Privacidad: ningun dato sale de la computadora

def test_docx_with_external_image_makes_no_network_requests(tmp_path):
    with _LocalHttpServer() as server:
        image_url = f'http://127.0.0.1:{server.port}/x.png'
        source = _make_docx_with_external_image(tmp_path / 'linked.docx', image_url)
        output = tmp_path / 'linked.md'

        result = _run_convert(source, output)
        _parse_response(result)

        assert server.requests == []


def test_html_with_external_image_makes_no_network_requests(tmp_path):
    with _LocalHttpServer() as server:
        image_url = f'http://127.0.0.1:{server.port}/x.png'
        html = (
            '<!doctype html><html><head>'
            f'<link rel="stylesheet" href="http://127.0.0.1:{server.port}/style.css">'
            '</head><body><h1>Pagina local</h1>'
            f'<img src="{image_url}" alt="externa">'
            '<p>Contenido visible sin red.</p></body></html>'
        )
        source = tmp_path / 'page.html'
        source.write_text(html, encoding='utf-8')
        output = tmp_path / 'page.md'

        _, markdown = _assert_ok(source, output)

        assert 'Contenido visible sin red.' in markdown
        assert server.requests == []
