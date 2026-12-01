import sys
from pathlib import Path
from PIL import Image, ImageDraw
d = Path(sys.argv[1]); out = Path(sys.argv[2])
libs = ['aiden0z', 'pptx-preview', 'pptxviewjs']
files = ['pptx_mixed_content_pptx__2', 'pptx_mixed_content_pptx__5', 'SampleShow_pptx__0', 'bar_chart_pptx__0', 'SmartArt_pptx__0', 'table_with_theme_pptx__0']
W, H = 480, 290
for half, fs in (('a', files[:3]), ('b', files[3:])):
    sheet = Image.new('RGB', (W * 3 + 40, (H + 24) * len(fs) + 24), 'white'); dr = ImageDraw.Draw(sheet)
    for ci, lib in enumerate(libs): dr.text((ci * (W + 20) + 5, 4), lib, fill='black')
    for ri, f in enumerate(fs):
        for ci, lib in enumerate(libs):
            p = d / f'{lib}__{f}.png'
            if p.exists():
                im = Image.open(p).convert('RGB'); im.thumbnail((W, H)); sheet.paste(im, (ci * (W + 20), 24 + ri * (H + 24)))
            dr.text((ci * (W + 20) + 5, 24 + ri * (H + 24) + H + 4), f, fill='gray')
    sheet.save(out / f'pptx-bakeoff-{half}.png')
