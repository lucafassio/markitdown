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
MAX_ZIP_BYTES = 500 * 1024 * 1024
IMAGE_EXTENSIONS = {'.jpg', '.jpeg', '.png', '.gif', '.webp', '.bmp', '.tif', '.tiff', '.heic', '.avif', '.ico'}
# markitdown los toma como texto comun y copia los codigos de adentro
RAW_EXTENSIONS = {'.rtf', '.eml', '.mht', '.mhtml', '.svg', '.ps', '.eps'}
PLAIN_EXTENSIONS = {'.txt', '.text', '.md', '.markdown', '.csv', '.tsv', '.log', '.tex', '.bib', '.rst', '.org', '.srt', '.vtt'}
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
        return 'utf-16'
    if b'\0' in data:
        return None

    try:
        data.decode('utf-8')
        return 'utf-8-sig' if data.startswith(b'\xef\xbb\xbf') else 'utf-8'
    except UnicodeDecodeError:
        pass

    # un texto viejo de windows en español o en ingles
    if extension in PLAIN_EXTENSIONS:
        try:
            data.decode('cp1252')
            return 'cp1252'
        except UnicodeDecodeError:
            pass

    return None


def count_chars(markdown):
    '''
    Cuenta letras y numeros de verdad, sin las marcas que agrega markitdown.
    '''
    text = re.sub(r'<!--.*?-->|\(cid:\d+\)', '', IMAGE_MARK.sub('', markdown), flags=re.DOTALL)
    return sum(char.isalnum() for char in text)


def find_missing_pages(data):
    '''
    Busca las paginas de un pdf que tienen contenido pero nada de texto, como las escaneadas.
        Args:
            data (bytes): contenido del pdf.
        Returns:
            missing (list): numeros de esas paginas, desde 1.
            page_count (int): cantidad de paginas.
    '''
    import pypdfium2

    missing = []
    document = pypdfium2.PdfDocument(data)

    for index in range(len(document)):
        page = document[index]
        text_page = page.get_textpage()
        has_text = any(char.isalnum() for char in text_page.get_text_range())
        if not has_text and next(page.get_objects(max_depth=1), None) is not None:
            missing.append(index + 1)
        text_page.close()
        page.close()

    return missing, len(document)


def check_pdf(data, char_count):
    '''
    Corta si al pdf le falta demasiado texto. Devuelve un aviso si faltan pocas paginas, o None.
    '''
    missing, page_count = find_missing_pages(data)
    shown = ', '.join(str(number) for number in missing[:10]) + (', ...' if len(missing) > 10 else '')

    if len(missing) > 0 and len(missing) >= page_count * MAX_MISSING_PAGES:
        raise Unconvertible(f'sin texto en {len(missing)} de {page_count} paginas ({shown}): parece escaneado')
    if char_count < page_count * MIN_CHARS_PER_PAGE:
        raise Unconvertible(f'casi sin texto: {char_count} letras en {page_count} paginas')
    if len(missing) > 0:
        return f'sin texto en las paginas {shown}'
    return None


def count_images(data, markdown):
    '''
    Cuenta las imagenes de un docx o pptx. Mira las dos cosas porque una imagen repetida se guarda una sola vez, y markitdown puede saltearse alguna.
    '''
    with zipfile.ZipFile(io.BytesIO(data)) as package:
        stored_count = sum('/media/' in name for name in package.namelist())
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

    extension = Path(name).suffix.lower()
    if len(data) == 0:
        raise Unconvertible('esta vacio')
    if extension in IMAGE_EXTENSIONS:
        raise Unconvertible('es una imagen')
    if extension in RAW_EXTENSIONS:
        raise Unconvertible(f'formato no soportado ({extension})')

    try:
        if extension == '.zip':
            return convert_zip(data)

        is_pdf = extension == '.pdf' or data.startswith(b'%PDF-')
        charset = None if is_pdf else find_charset(data, extension)
        stream_info = StreamInfo(extension=extension or None, filename=Path(name).name, charset=charset)
        markdown = build_markitdown(extension).convert_stream(io.BytesIO(data), stream_info=stream_info).markdown
        char_count = count_chars(markdown)

        if is_pdf:
            return markdown, check_pdf(data, char_count)
        if char_count == 0:
            raise Unconvertible('salio sin texto')
        if extension in ('.docx', '.pptx'):
            image_count = count_images(data, markdown)
            if char_count < image_count * MIN_CHARS_PER_IMAGE:
                raise Unconvertible(f'casi sin texto: {char_count} letras y {image_count} imagenes')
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
    cut_network()
    print('\n' + json.dumps(convert_file(Path(sys.argv[1]), Path(sys.argv[2]))))
