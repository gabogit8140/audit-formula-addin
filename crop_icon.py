import sys
from PIL import Image

source_path = r"C:\Users\Francois.Gaborel\.gemini\antigravity\brain\4a1e7a54-aea2-4465-8d54-5b22781e392c\audit_formula_icon_transparent_1773142523018.png"
assets_dir = r"c:\Users\Francois.Gaborel\Downloads\React Add-in\react-excel-addin\assets"

def crop_and_resize(src, dest, size):
    img = Image.open(src).convert("RGBA")
    
    # Find bounding box of non-transparent pixels
    bbox = img.getbbox()
    if bbox:
        img = img.crop(bbox)
        
    # Resize to exact manifest dimensions
    img_resized = img.resize((size, size), Image.Resampling.LANCZOS)
    img_resized.save(dest)

sizes = [16, 32, 64, 80, 128]
for size in sizes:
    dest_path = f"{assets_dir}\\icon-{size}.png"
    crop_and_resize(source_path, dest_path, size)

# Also do logo-filled
crop_and_resize(source_path, f"{assets_dir}\\logo-filled.png", 80)

print("Successfully cropped and resized icons")
