import json
import shutil
from pathlib import Path
from contextlib import closing
from threading import Lock
from uuid import uuid4

import pypdfium2 as pdfium

PDF_LOCK = Lock()
DPI = 150


def pages_directory(original: Path):
    return original.with_suffix('.pages')


def render_pdf(original: Path):
    output = pages_directory(original)
    with PDF_LOCK:
        if (output / 'manifest.json').is_file():
            return json.loads((output / 'manifest.json').read_text())
        temporary = output.with_name(uuid4().hex + '.rendering')
        temporary.mkdir()
        try:
            with pdfium.PdfDocument(original) as pdf:
                total = len(pdf)
                if not total:
                    raise ValueError('PDF 没有页面')
                pages = list(range(1, total + 1)) if total <= 15 else [
                    *range(1, 13), *range(total - 2, total + 1)]
                for number in pages:
                    save_page(pdf, number, temporary / f'{number}.png')
            manifest = {'total': total, 'pages': pages}
            (temporary / 'manifest.json').write_text(json.dumps(manifest))
            output.mkdir(exist_ok=True)
            for page in pages:
                (temporary / f'{page}.png').replace(output / f'{page}.png')
            (temporary / 'manifest.json').replace(output / 'manifest.json')
            return manifest
        finally:
            shutil.rmtree(temporary, ignore_errors=True)


def save_page(pdf, number, destination):
    with closing(pdf[number - 1]) as page:
        width, height = page.get_size()
        scale = DPI / 72
        if width * height * scale ** 2 > 25_000_000:
            raise ValueError(f'第 {number} 页尺寸过大')
        with closing(page.render(scale=scale)) as bitmap:
            with bitmap.to_pil() as image:
                image.save(destination, format='PNG', dpi=(DPI, DPI))


def render_pdf_page(original: Path, number: int):
    output = pages_directory(original)
    path = output / f'{number}.png'
    with PDF_LOCK:
        if not path.is_file():
            with pdfium.PdfDocument(original) as pdf:
                if not 1 <= number <= len(pdf):
                    raise IndexError(number)
                output.mkdir(exist_ok=True)
                temporary = output / f'{number}.tmp'
                try:
                    with temporary.open('wb') as stream:
                        save_page(pdf, number, stream)
                    temporary.rename(path)
                finally:
                    temporary.unlink(missing_ok=True)
    return path
