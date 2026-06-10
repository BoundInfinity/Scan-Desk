from PIL import Image
import sys
import os

SUPPORTED_EXTENSIONS = ('.png', '.jpg', '.jpeg', '.bmp', '.tiff')

def strip_file_metadata(image_path, output_path=None):
    if output_path is None:
        output_path = image_path  # Overwrite in-place
        
    try:
        with Image.open(image_path) as img:
            # Check if there is EXIF metadata or other common metadata in the info dictionary
            has_exif = bool(img.getexif())
            # Common metadata fields that could contain details we want to clean
            metadata_keys = {'exif', 'icc_profile', 'photoshop', 'xmp', 'comment', 'adobe'}
            has_info_metadata = any(key in img.info for key in metadata_keys)
            
            # If no metadata is present, skip to avoid unnecessary writes
            if not (has_exif or has_info_metadata):
                # Unless we are saving to a DIFFERENT output path, we can skip
                if os.path.abspath(image_path) == os.path.abspath(output_path):
                    # Quietly skip since it's already clean
                    return
            
            # Create a brand new image with the exact same dimensions and mode to discard EXIF/metadata
            clean_img = Image.new(img.mode, img.size)
            clean_img.paste(img)
            
            # Save without metadata
            clean_img.save(output_path)
        print(f"Success: Stripped metadata -> {image_path}")
    except Exception as e:
        print(f"Error stripping {image_path}: {e}")

def process_path(target_path):
    target_path = os.path.abspath(target_path)
    
    if os.path.isdir(target_path):
        print(f"Scanning directory recursively: {target_path}")
        count = 0
        for root, _, files in os.walk(target_path):
            # Skip virtual environments and git directories to prevent errors/infinite loops
            if any(part in root.split(os.sep) for part in ('.venv', 'venv', '.git', '__pycache__')):
                continue
                
            for file in files:
                if file.lower().endswith(SUPPORTED_EXTENSIONS):
                    file_path = os.path.join(root, file)
                    strip_file_metadata(file_path)
                    count += 1
        print(f"Done. Processed {count} image(s) recursively.")
    elif os.path.isfile(target_path):
        if len(sys.argv) >= 3:
            strip_file_metadata(target_path, sys.argv[2])
        else:
            strip_file_metadata(target_path)
    else:
        print(f"Error: Target path does not exist: {target_path}")
        sys.exit(1)

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage:")
        print("  1. Recursive folder in-place strip:")
        print("     uv run python scripts/strip_meta.py <folder_path>")
        print("  2. Single file save as new:")
        print("     uv run python scripts/strip_meta.py <input_image> <output_image>")
        print("  3. Single file in-place strip:")
        print("     uv run python scripts/strip_meta.py <input_image>")
    else:
        process_path(sys.argv[1])
