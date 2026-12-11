"""Encode the supplied, unmodified logo into the Windows icon container."""
from pathlib import Path
from PIL import Image, ImageOps

root = Path(__file__).resolve().parents[1]
with Image.open(root/'app/assets/wenzaoshe.png') as source:
    icon = Image.new('RGBA', (256, 256), 'white')
    fitted = ImageOps.contain(source.convert('RGBA'), (256, 256), Image.Resampling.LANCZOS)
    icon.alpha_composite(fitted, ((256-fitted.width)//2, (256-fitted.height)//2))
    icon.save(root/'app/assets/wenzaoshe.ico', format='ICO', sizes=[(16,16),(24,24),(32,32),(48,48),(64,64),(128,128),(256,256)])
