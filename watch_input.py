import fcntl
import math
import sys
import time
from process_pdfs import BASE_DIR, INPUT_DIR, convert_all_pdfs, get_pdf_paths


DEBOUNCE_SECONDS = 5
POLL_SECONDS = 0.5
LOCK_PATH = BASE_DIR / 'watch.lock'


def snapshot_pdfs():
    '''
    Devuelve el conjunto (nombre, tamano, mtime) de los pdf en input/. Si un archivo se sigue copiando cambia el tamano o el mtime.
    '''
    entries = set()
    for pdf_path in get_pdf_paths():
        try:
            stat = pdf_path.stat()
        except FileNotFoundError:
            continue
        entries.add((pdf_path.name, stat.st_size, stat.st_mtime_ns))
    return entries


def watch():
    '''
    Mira input/ y convierte cuando pasan DEBOUNCE_SECONDS sin que entre nada nuevo. Cada archivo nuevo o modificado reinicia el contador.
    '''
    INPUT_DIR.mkdir(exist_ok=True)
    # el contador solo tiene sentido en consola, no en el log
    interactive = sys.stdout.isatty()
    print(f'mirando {INPUT_DIR} (ctrl+c para salir)', flush=True)
    previous = set()
    deadline = None
    last_shown = None

    while True:
        current = snapshot_pdfs()
        # solo altas o cambios reinician el contador, los borrados no
        if current - previous:
            deadline = time.monotonic() + DEBOUNCE_SECONDS
        previous = current

        if deadline is not None:
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                if interactive:
                    print('\r' + ' ' * 40 + '\r', end='')
                print(time.strftime('%Y-%m-%d %H:%M:%S'), 'convirtiendo', flush=True)
                convert_all_pdfs()
                sys.stdout.flush()
                previous = snapshot_pdfs()
                deadline = None
                last_shown = None
            else:
                shown = math.ceil(remaining)
                if interactive and shown != last_shown:
                    print(f'\rconvirtiendo en {shown}s...  ', end='', flush=True)
                    last_shown = shown

        time.sleep(POLL_SECONDS)


def lock_watcher():
    '''
    Toma un lock sobre watch.lock para que no corran dos watchers a la vez sobre input/. Devuelve None si ya lo tiene otro.
    '''
    lock_file = open(LOCK_PATH, 'w')
    try:
        fcntl.flock(lock_file, fcntl.LOCK_EX | fcntl.LOCK_NB)
    except BlockingIOError:
        lock_file.close()
        return None
    return lock_file


if __name__ == '__main__':
    # guardamos el archivo abierto porque el lock vive lo que vive el proceso
    lock_file = lock_watcher()
    if lock_file is None:
        print('ya hay un watcher corriendo, salgo', flush=True)
        sys.exit(0)

    try:
        watch()
    except KeyboardInterrupt:
        print('\nchau')
