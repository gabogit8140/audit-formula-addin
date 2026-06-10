import os
import sys
from PIL import Image

def get_project_paths():
    """Resolves absolute paths for assets based on the script location."""
    script_dir = os.path.dirname(os.path.abspath(__file__))
    project_dir = os.path.dirname(script_dir)
    png_path = os.path.join(project_dir, 'assets', 'icon-128.png')
    ico_path = os.path.join(project_dir, 'assets', 'icon.ico')
    return png_path, ico_path

def convert_png_to_ico(png_path, ico_path, sizes=None):
    """Converts a PNG image to a multi-resolution ICO file."""
    if sizes is None:
        sizes = [(16, 16), (32, 32), (48, 48), (64, 64), (128, 128)]
    
    if not os.path.exists(png_path):
        raise FileNotFoundError(f"Source PNG not found at {png_path}")

    print(f"Opening source PNG: {png_path}")
    img = Image.open(png_path)
    
    print(f"Saving multi-size ICO: {ico_path} with sizes: {sizes}")
    img.save(ico_path, format="ICO", sizes=sizes)

def main():
    try:
        png_path, ico_path = get_project_paths()
        convert_png_to_ico(png_path, ico_path)
        print("Icon generated successfully!")
    except Exception as e:
        print(f"Error generating icon: {e}", file=sys.stderr)
        sys.exit(1)

if __name__ == "__main__":
    main()
