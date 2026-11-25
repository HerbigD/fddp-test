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
        if output.exists():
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
                    with closing(pdf[number - 1]) as page:
                        width, height = page.get_size()
                        scale = DPI / 72
                        if width * height * scale ** 2 > 25_000_000:
                            raise ValueError(f'第 {number} 页尺寸过大')
                        with closing(page.render(scale=scale)) as bitmap:
                            with bitmap.to_pil() as image:
                                image.save(temporary / f'{number}.png', dpi=(DPI, DPI))
            manifest = {'total': total, 'pages': pages}
            (temporary / 'manifest.json').write_text(json.dumps(manifest))
            temporary.rename(output)
            return manifest
        finally:
            shutil.rmtree(temporary, ignore_errors=True)
