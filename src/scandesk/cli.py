import argparse
import sys
import os
import subprocess
from scandesk import core as scanner_core

def run_webui():
    """Launch the Streamlit Web UI application."""
    current_dir = os.path.dirname(os.path.abspath(__file__))
    app_path = os.path.join(current_dir, "app.py")
    
    if not os.path.exists(app_path):
        print(f"Error: Streamlit UI script not found at {app_path}")
        sys.exit(1)
        
    print("Starting Streamlit Web UI...")
    # Executing 'streamlit run app.py' inside the current virtual environment using the active Python interpreter.
    # This avoids uv trampoline issues on Windows by calling streamlit as a python module.
    try:
        subprocess.run([sys.executable, "-m", "streamlit", "run", app_path])
    except KeyboardInterrupt:
        print("\nWeb UI stopped.")
    except Exception as e:
        print(f"Failed to start Streamlit Web UI: {e}")
        print("Please try running: streamlit run app.py")

def main():
    parser = argparse.ArgumentParser(
        description="ScanDesk (Generic WIA Scan-to-PDF Utility)",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # List all connected scanning devices
  scandesk --list
  
  # Scan using Windows native scan dialog (recommended for custom crop/preview)
  scandesk --native --output document.pdf
  
  # Scan silently using default settings
  scandesk --silent --output doc_silent.pdf
  
  # Scan silently at 150 DPI in grayscale
  scandesk --silent --dpi 150 --mode gray --output doc_gray.pdf
  
  # Launch the interactive Streamlit Web UI
  scandesk-gui
"""
    )
    
    # Action arguments
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--list", action="store_true", help="List all detected WIA scanning devices.")
    group.add_argument("--native", action="store_true", help="Trigger scan using the native Windows Scan dialog.")
    group.add_argument("--silent", action="store_true", help="Perform a programmatic scan without showing a UI.")
    group.add_argument("--webui", action="store_true", help="Launch the local Streamlit Web UI in your browser.")
    
    # Configuration arguments (mostly for --silent mode)
    parser.add_argument("--device-id", type=str, default=None, help="Specific WIA Device ID to scan with.")
    parser.add_argument("--dpi", type=int, default=300, choices=[75, 100, 150, 200, 300, 400, 600, 1200], help="Resolution DPI (default: 300).")
    parser.add_argument("--mode", type=str, default="color", choices=["color", "gray", "bw"], help="Scan color mode (default: color).")
    parser.add_argument("--source", type=str, default="flatbed", choices=["flatbed", "feeder"], help="Document feeder or flatbed platen (default: flatbed).")
    parser.add_argument("--brightness", type=int, default=0, help="Brightness offset (-1000 to 1000, default: 0).")
    parser.add_argument("--contrast", type=int, default=0, help="Contrast offset (-1000 to 1000, default: 0).")
    parser.add_argument("--output", type=str, default="scan_output.pdf", help="Output PDF file path (default: scan_output.pdf).")
    
    args = parser.parse_args()
    
    # 1. List devices action
    if args.list:
        devices = scanner_core.list_devices()
        if not devices:
            print("No WIA scanning devices found. Ensure the scanner is plugged in, powered on, and recognized by Windows.")
            sys.exit(0)
            
        print("Detected WIA Scanning Devices:")
        print("-" * 60)
        for idx, dev in enumerate(devices, 1):
            print(f"[{idx}] Name: {dev['name']}")
            print(f"    ID:   {dev['id']}")
            print(f"    Desc: {dev['description']}")
            print("-" * 60)
        sys.exit(0)
        
    # 2. Web UI action
    if args.webui:
        run_webui()
        sys.exit(0)
        
    # 3. Scanning actions (Native or Silent)
    # Output PDF path is required. Ensure it ends in .pdf
    output_pdf = args.output
    if not output_pdf.lower().endswith(".pdf"):
        output_pdf += ".pdf"
        
    # Temporary image file to save raw scan
    temp_img_path = os.path.abspath(f"temp_scan_page.png")
    
    try:
        print("Initializing scan...")
        if args.native:
            print("Opening Windows Select & Scan dialog...")
            scanned_file = scanner_core.scan_page(
                output_path=temp_img_path,
                use_native_dialog=True
            )
        else:
            print(f"Scanning programmatically (DPI={args.dpi}, Mode={args.mode}, Source={args.source})...")
            scanned_file = scanner_core.scan_page(
                output_path=temp_img_path,
                device_id=args.device_id,
                dpi=args.dpi,
                mode=args.mode,
                brightness=args.brightness,
                contrast=args.contrast,
                document_source=args.source,
                use_native_dialog=False
            )
            
        if scanned_file and os.path.exists(scanned_file):
            print("Page acquired. Converting to PDF...")
            # Compile to PDF
            scanner_core.compile_pdf([scanned_file], output_pdf, dpi=args.dpi)
            
            # Clean up temp image
            try:
                os.remove(scanned_file)
            except OSError:
                pass
                
            print(f"Scan complete! PDF saved to: {os.path.abspath(output_pdf)}")
        else:
            print("Error: Scanner did not return any image data.")
            sys.exit(1)
            
    except Exception as e:
        print(f"\nError occurred: {e}", file=sys.stderr)
        # Cleanup temp file if exists
        if os.path.exists(temp_img_path):
            try:
                os.remove(temp_img_path)
            except OSError:
                pass
        sys.exit(1)

if __name__ == "__main__":
    main()
