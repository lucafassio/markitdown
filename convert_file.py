'''
Convierte un archivo a markdown, sin red: python convert_file.py <entrada> <salida.md>
La ultima linea que imprime es un json: {"ok": true, "aviso": ...} o {"ok": false, "motivo": ...}. No toca la entrada.
Complementos que necesita: uv pip install -e 'packages/markitdown[pdf,docx,pptx,xlsx,xls,outlook]'
'''
import io
import json
import os
import re
import sys
import zipfile
from pathlib import Path


MIN_CHARS_PER_PAGE = 50
MIN_CHARS_PER_IMAGE = 50
MAX_MISSING_PAGES = 0.1
# parte de la pagina que tapa una imagen para pensar que es un escaneo
SCAN_AREA = 0.5
MAX_CONTROL_CHARS = 0.01
MAX_ZIP_BYTES = 500 * 1024 * 1024
IMAGE_EXTENSIONS = {'.jpg', '.jpeg', '.png', '.gif', '.webp', '.bmp', '.tif', '.tiff', '.heic', '.avif', '.ico'}
# markitdown los toma como texto comun y copia los codigos de adentro
RAW_EXTENSIONS = {'.rtf', '.eml', '.mht', '.mhtml', '.svg', '.ps', '.eps'}
PLAIN_EXTENSIONS = {'.txt', '.text', '.md', '.markdown', '.csv', '.tsv', '.log', '.tex', '.bib', '.rst', '.org', '.srt', '.vtt'}
HTML_EXTENSIONS = {'.html', '.htm'}
DATA_EXTENSIONS = {'.json', '.jsonl', '.xml', '.rss', '.atom', '.ipynb'}
OFFICE_EXTENSIONS = {'.docx', '.pptx', '.xlsx', '.epub'}
KNOWN_EXTENSIONS = PLAIN_EXTENSIONS | HTML_EXTENSIONS | DATA_EXTENSIONS | OFFICE_EXTENSIONS | {'.pdf', '.xls', '.msg', '.zip'}
IMAGE_MARK = re.compile(r'!\[[^\]]*\]\([^)]*\)')


class Unconvertible(Exception):
    pass


def cut_network():
    '''
    Deja al proceso en una red vacia. Si el sistema no lo permite corta con un error, para no convertir con red.
    '''
    os.unshare(os.CLONE_NEWUSER | os.CLONE_NEWNET)


def build_markitdown(extension):
    '''
    Arma markitdown solo con los conversores que trabajan en la computadora. Una extension conocida usa solo el suyo, asi un archivo roto falla en vez de salir como texto con basura.
        Args:
            extension (str): extension del archivo, en minuscula y con punto.
        Returns:
            markitdown (MarkItDown): instancia lista para convertir.
    '''
    from markitdown import MarkItDown, PRIORITY_GENERIC_FILE_FORMAT
    from markitdown import converters

    by_extension = {
        '.pdf': converters.PdfConverter,
        '.docx': converters.DocxConverter,
        '.pptx': converters.PptxConverter,
        '.xlsx': converters.XlsxConverter,
        '.xls': converters.XlsConverter,
        '.epub': converters.EpubConverter,
        '.msg': converters.OutlookMsgConverter,
        '.ipynb': converters.IpynbConverter,
    }
    markitdown = MarkItDown(enable_builtins=False, enable_plugins=False)

    if extension in by_extension:
        markitdown.register_converter(by_extension[extension]())
        return markitdown

    for converter in (converters.PlainTextConverter, converters.HtmlConverter):
        markitdown.register_converter(converter(), priority=PRIORITY_GENERIC_FILE_FORMAT)

    for converter in (converters.RssConverter, converters.CsvConverter, *by_extension.values()):
        markitdown.register_converter(converter())

    return markitdown


def find_charset(data, extension):
    '''
    Elige la codificacion mirando el archivo entero, porque markitdown decide con el principio y puede romper las letras especiales. Devuelve None si no parece texto.
    '''
    if data.startswith((b'\xff\xfe', b'\xfe\xff')):
        # un binario cualquiera puede empezar igual, pero no da letras de verdad
        text = data.decode('utf-16', errors='replace')
        broken_count = sum(char == '\ufffd' or not (char.isprintable() or char.isspace()) for char in text)
        return 'utf-16' if broken_count <= len(text) * MAX_CONTROL_CHARS else None
    if b'\0' in data:
        return None

    try:
        data.decode('utf-8')
        return 'utf-8-sig' if data.startswith(b'\xef\xbb\xbf') else 'utf-8'
    except UnicodeDecodeError:
        pass

    # un texto viejo de windows en español o en ingles, salvo que la pagina diga otra cosa
    if extension in PLAIN_EXTENSIONS | HTML_EXTENSIONS:
        declared = re.search(rb'charset=["\']?([\w-]+)', data[:4096], re.IGNORECASE) if extension in HTML_EXTENSIONS else None

        for charset in ([declared.group(1).decode('ascii')] if declared else []) + ['cp1252']:
            try:
                data.decode(charset)
                return charset
            except (UnicodeDecodeError, LookupError):
                continue

    return None


def opens_as_pdf(data):
    import pypdfium2

    try:
        pypdfium2.PdfDocument(data).close()
        return True
    except pypdfium2.PdfiumError:
        return False


def find_extension(name, data):
    '''
    Devuelve la extension en minuscula. Si no es una conocida la busca en el contenido, para aplicarle los mismos controles.
    '''
    extension = Path(name).suffix.lower()
    if extension in KNOWN_EXTENSIONS | IMAGE_EXTENSIONS | RAW_EXTENSIONS:
        return extension
    # un pdf puede ser todo texto simple por adentro, y una nota puede empezar igual que un pdf
    if data.startswith(b'%PDF-') and (find_charset(data, extension) is None or opens_as_pdf(data)):
        return '.pdf'

    if data.startswith(b'PK') and zipfile.is_zipfile(io.BytesIO(data)):
        with zipfile.ZipFile(io.BytesIO(data)) as package:
            names = set(package.namelist())
        markers = {'word/document.xml': '.docx', 'ppt/presentation.xml': '.pptx', 'xl/workbook.xml': '.xlsx', 'META-INF/container.xml': '.epub'}
        return next((found for marker, found in markers.items() if marker in names), extension)

    if data.startswith(b'\xd0\xcf\x11\xe0'):
        import olefile

        with olefile.OleFileIO(io.BytesIO(data)) as package:
            names = {path[0] for path in package.listdir()}
        if '__properties_version1.0' in names:
            return '.msg'
        if names & {'Workbook', 'Book'}:
            return '.xls'

    return extension


def count_chars(markdown, extension=''):
    '''
    Cuenta letras y numeros de verdad, sin las marcas y los titulos fijos que agrega markitdown.
    '''
    text = re.sub(r'<!--.*?-->|\(cid:\d+\)', '', IMAGE_MARK.sub('', markdown), flags=re.DOTALL)
    if extension in ('.xlsx', '.xls'):
        text = re.sub(r'^## .*$|\bNaN\b|Unnamed: \d+', '', text, flags=re.MULTILINE)
    if extension == '.msg':
        text = text.partition('## Content')[2]
    if extension == '.ipynb':
        text = re.sub(r'^```\w*$', '', text, flags=re.MULTILINE)
    return sum(char.isalnum() for char in text)


def add_notebook_outputs(data):
    '''
    Agrega lo que imprimio cada celda de un notebook como texto, porque markitdown lo saltea.
        Args:
            data (bytes): contenido del .ipynb.
        Returns:
            data (bytes): notebook con una celda de texto despues de cada una que imprimio algo.
            image_count (int): salidas que son solo imagenes y no se pueden pasar a texto.
    '''
    notebook = json.loads(data.decode('utf-8-sig'))
    cells = []
    image_count = 0

    for cell in notebook.get('cells', []):
        cells.append(cell)

        for output in cell.get('outputs') or []:
            content = output.get('data') or {}
            text = output.get('text') or content.get('text/plain') or output.get('traceback') or ''
            text = text if isinstance(text, str) else ''.join(text)
            image_count += any(key.startswith('image/') for key in content)
            if text.strip() != '':
                cells.append({'cell_type': 'markdown', 'source': [f'```\n{text.rstrip()}\n```']})

    return json.dumps({**notebook, 'cells': cells}).encode('utf-8'), image_count


def check_outlook(data):
    '''
    Corta si el correo trae adjuntos, porque markitdown no los convierte.
    '''
    import olefile

    with olefile.OleFileIO(io.BytesIO(data)) as message:
        attachments = {path[0] for path in message.listdir() if path[0].startswith('__attach_version1.0')}
    if len(attachments) > 0:
        raise Unconvertible(f'el correo trae {len(attachments)} adjuntos que no se convierten')


def is_scan(page):
    '''
    Dice si una imagen tapa buena parte de la pagina.
    '''
    import pypdfium2.raw as pdfium_raw

    width, height = page.get_size()

    for image in page.get_objects(filter=[pdfium_raw.FPDF_PAGEOBJ_IMAGE]):
        bounds = image.get_bounds()
        container = image.container

        # si esta adentro de un formulario, sus medidas son las del formulario
        while container is not None:
            bounds = container.get_matrix().on_rect(*bounds)
            container = container.container

        left, bottom, right, top = bounds
        if (right - left) * (top - bottom) >= width * height * SCAN_AREA:
            return True

    return False


def inspect_pages(data):
    '''
    Busca las paginas de un pdf que tienen contenido pero les falta el texto. Una escaneada puede traer apenas el numero de pagina.
        Args:
            data (bytes): contenido del pdf.
        Returns:
            missing (list): numeros de esas paginas, desde 1.
            page_count (int): cantidad de paginas.
            char_count (int): letras que tiene el pdf, leidas por otro camino que el de markitdown.
    '''
    import pypdfium2

    missing = []
    char_count = 0
    document = pypdfium2.PdfDocument(data)

    for index in range(len(document)):
        page = document[index]
        text_page = page.get_textpage()
        page_chars = sum(char.isalnum() for char in text_page.get_text_range())
        char_count += page_chars
        has_content = next(page.get_objects(max_depth=1), None) is not None
        if (page_chars == 0 and has_content) or (page_chars < MIN_CHARS_PER_PAGE and is_scan(page)):
            missing.append(index + 1)
        text_page.close()
        page.close()

    return missing, len(document), char_count


def check_pdf(data, char_count):
    '''
    Corta si al pdf le falta demasiado texto. Devuelve un aviso si faltan pocas paginas, o None.
    '''
    missing, page_count, expected_count = inspect_pages(data)
    shown = ', '.join(str(number) for number in missing[:10]) + (', ...' if len(missing) > 10 else '')

    if len(missing) > 0 and len(missing) >= page_count * MAX_MISSING_PAGES:
        raise Unconvertible(f'sin texto en {len(missing)} de {page_count} paginas ({shown}): parece escaneado')
    if char_count < page_count * MIN_CHARS_PER_PAGE:
        raise Unconvertible(f'casi sin texto: {char_count} letras en {page_count} paginas')
    if char_count < expected_count / 2:
        raise Unconvertible(f'salio incompleto: {char_count} letras de unas {expected_count}')
    if len(missing) > 0:
        return f'sin texto en las paginas {shown}'
    return None


def count_images(data, markdown):
    '''
    Cuenta las imagenes y graficos de un docx, pptx, xlsx o epub. Mira las dos cosas porque una imagen repetida se guarda una sola vez, y markitdown puede saltearse alguna.
    '''
    with zipfile.ZipFile(io.BytesIO(data)) as package:
        names = [name for name in package.namelist() if not name.startswith('docProps/') and not name.endswith('/')]
    stored_count = sum('/media/' in name or '/charts/chart' in name or Path(name).suffix.lower() in IMAGE_EXTENSIONS for name in names)
    return max(stored_count, len(IMAGE_MARK.findall(markdown)))


def explain(error):
    '''
    Resume en una linea por que fallo markitdown.
    '''
    from markitdown import UnsupportedFormatException

    if isinstance(error, UnsupportedFormatException):
        return 'formato no soportado'

    # el error de verdad viene adentro del que arma markitdown
    attempts = getattr(error, 'attempts', None) or []
    if len(attempts) > 0 and attempts[-1].exc_info is not None:
        error = attempts[-1].exc_info[1]
    if 'password' in f'{type(error).__name__} {error}'.lower():
        return 'pide contraseña'
    detail = ' '.join(str(error).split())[:200]
    return f'no se pudo leer: {type(error).__name__} {detail}'.strip()


def convert_zip(data):
    '''
    Convierte todo lo que hay en un zip. Si algo no se puede, corta: el zip se borra despues y se perderia sin aviso.
    '''
    sections = []
    failures = []
    warnings = []

    with zipfile.ZipFile(io.BytesIO(data)) as package:
        members = [
            member for member in package.infolist()
            if not member.is_dir() and not member.filename.startswith('__MACOSX/') and Path(member.filename).name != '.DS_Store'
        ]
        if len(members) == 0:
            raise Unconvertible('el zip esta vacio')
        if sum(member.file_size for member in members) > MAX_ZIP_BYTES:
            raise Unconvertible('el zip es demasiado grande')

        for member in members:
            name = member.filename
            if Path(name).suffix.lower() == '.zip':
                failures.append(f'{name} (otro zip)')
                continue

            try:
                markdown, warning = convert_data(name, package.read(member))
            except Unconvertible as error:
                failures.append(f'{name} ({error})')
                continue

            sections.append(f'## File: {name}\n\n{markdown}')
            if warning is not None:
                warnings.append(f'{name}: {warning}')

    if len(failures) > 0:
        raise Unconvertible('adentro del zip no se pudo convertir: ' + '; '.join(failures))
    return '\n\n'.join(sections), '; '.join(warnings) or None


def convert_data(name, data):
    '''
    Convierte el contenido de un archivo y controla que haya salido bien.
        Args:
            name (str): nombre del archivo, para saber la extension.
            data (bytes): contenido.
        Returns:
            markdown (str): texto convertido.
            warning (str): algo para mirar aunque haya salido bien, o None.
    '''
    from markitdown import StreamInfo

    if len(data) == 0:
        raise Unconvertible('esta vacio')
    try:
        extension = find_extension(name, data)
    except Exception as error:
        raise Unconvertible(explain(error)) from error
    if extension in IMAGE_EXTENSIONS:
        raise Unconvertible('es una imagen')
    if extension in RAW_EXTENSIONS:
        raise Unconvertible(f'formato no soportado ({extension})')

    try:
        if extension == '.zip':
            return convert_zip(data)

        source = data
        image_count = 0
        charset = None
        if extension == '.ipynb':
            source, image_count = add_notebook_outputs(data)
        if extension == '.msg':
            check_outlook(data)
        if extension not in OFFICE_EXTENSIONS | {'.pdf', '.xls', '.msg'}:
            charset = find_charset(source, extension)
            if charset is None and extension in KNOWN_EXTENSIONS and b'\0' in source:
                raise Unconvertible('por adentro no es un texto')

        stream_info = StreamInfo(extension=extension or None, filename=Path(name).name, charset=charset)
        markdown = build_markitdown(extension).convert_stream(io.BytesIO(source), stream_info=stream_info).markdown
        char_count = count_chars(markdown, extension)

        if extension == '.pdf':
            return markdown, check_pdf(data, char_count)
        if char_count == 0:
            raise Unconvertible('salio sin texto')
        if extension in OFFICE_EXTENSIONS:
            image_count = count_images(data, markdown)
        if char_count < image_count * MIN_CHARS_PER_IMAGE:
            raise Unconvertible(f'casi sin texto: {char_count} letras y {image_count} imagenes')
        if extension == '.ipynb' and image_count > 0:
            return markdown, f'no entraron {image_count} graficos'
        return markdown, None
    except Unconvertible:
        raise
    except Exception as error:
        raise Unconvertible(explain(error)) from error


def convert_file(input_path, output_path):
    '''
    Convierte un archivo y escribe el markdown, sin pisar nada.
        Args:
            input_path (Path): archivo a convertir.
            output_path (Path): donde queda el markdown.
        Returns:
            result (dict): el json que se imprime.
    '''
    try:
        markdown, warning = convert_data(input_path.name, input_path.read_bytes())
    except Unconvertible as error:
        return {'ok': False, 'motivo': str(error)}
    except OSError as error:
        return {'ok': False, 'motivo': f'no se pudo leer: {error.strerror}'}

    try:
        with open(output_path, 'x', encoding='utf-8', errors='replace') as output_file:
            output_file.write(markdown.strip() + '\n')
    except FileExistsError:
        return {'ok': False, 'motivo': 'la salida ya existe'}

    return {'ok': True, 'aviso': warning}


if __name__ == '__main__':
    if len(sys.argv) != 3:
        sys.exit('uso: python convert_file.py <entrada> <salida.md>')
    try:
        cut_network()
    except OSError as error:
        # el problema no es del archivo: pasajera dice que vale la pena probar de nuevo
        print(json.dumps({'ok': False, 'motivo': f'no se pudo cortar la red, asi que no se convirtio: {error.strerror}', 'pasajera': True}))
        sys.exit(0)
    print('\n' + json.dumps(convert_file(Path(sys.argv[1]), Path(sys.argv[2]))))
