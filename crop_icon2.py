import sys
import os
from PIL import Image, ImageChops

source_path = r"C:\Users\Francois.Gaborel\.gemini\antigravity\brain\4a1e7a54-aea2-4465-8d54-5b22781e392c\audit_formula_tight_icon_1773143250785.png"
assets_dir = r"c:\Users\Francois.Gaborel\Downloads\React Add-in\react-excel-addin\assets"

def remove_background_and_crop(src, dest, size):
    img = Image.open(src).convert("RGBA")
    
    # Get the background color from the top-left corner
    bg_color = img.getpixel((0, 0))
    
    # Create a new image data list where the background color (or similar) is transparent
    data = img.getdata()
    new_data = []
    
    # Tolerance for background color matching
    tolerance = 30
    
    for item in data:
        # Check if pixel is close to background color
        if (abs(item[0] - bg_color[0]) < tolerance and 
            abs(item[1] - bg_color[1]) < tolerance and 
            abs(item[2] - bg_color[2]) < tolerance):
            new_data.append((255, 255, 255, 0)) # Transparent
        else:
            new_data.append(item)
            
    img.putdata(new_data)
    
    # Now find the bounding box of non-transparent areas
    bbox = img.getbbox()
    if bbox:
        img = img.crop(bbox)
        
    # Resize to exact requirements
    img_resized = img.resize((size, size), Image.Resampling.LANCZOS)
    img_resized.save(dest)

print("Processing images...")
sizes = [16, 32, 64, 80, 128]
for size in sizes:
    dest_path = os.path.join(assets_dir, f"icon-{size}.png")
    remove_background_and_crop(source_path, dest_path, size)

remove_background_and_crop(source_path, os.path.join(assets_dir, "logo-filled.png"), 80)
print("Done processing images.")
