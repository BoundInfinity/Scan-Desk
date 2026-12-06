import os
import win32com.client
from PIL import Image
Image.init()
import pywintypes
import pythoncom
import logging

# Configure application-wide logging
logger = logging.getLogger("scanner_studio")
logger.setLevel(logging.DEBUG)

if not logger.handlers:
    formatter = logging.Formatter('%(asctime)s - %(name)s - %(levelname)s - %(message)s')
    # File handler (logs all details, including debug)
    try:
        fh = logging.FileHandler("app.log", encoding="utf-8")
        fh.setLevel(logging.DEBUG)
        fh.setFormatter(formatter)
        logger.addHandler(fh)
    except Exception:
        pass

    # Console handler (logs info and above)
    ch = logging.StreamHandler()
    ch.setLevel(logging.INFO)
    ch.setFormatter(formatter)
    logger.addHandler(ch)

# WIA Property Constants
WIA_DEVICE_TYPE_SCANNER = 1

def is_scanner_device(device_type):
    """Checks if a WIA device type matches a scanner in WIA 1.0 or 2.0."""
    major_type = device_type >> 16
    if major_type == 0:
        major_type = device_type & 0xFFFF
    return major_type == WIA_DEVICE_TYPE_SCANNER

# Device Properties
WIA_DPS_HORIZONTAL_BED_SIZE = 3074
WIA_DPS_VERTICAL_BED_SIZE = 3075
WIA_DPS_DOCUMENT_HANDLING_STATUS = 3087
WIA_DPS_DOCUMENT_HANDLING_SELECT = 3088

# WIA Property SubTypes (WiaSubType enum)
WIA_SUBTYPE_UNSPECIFIED = 0
WIA_SUBTYPE_RANGE = 1
WIA_SUBTYPE_LIST = 2
WIA_SUBTYPE_FLAG = 3

# Item Properties
WIA_IPS_CUR_INTENT = 6146
WIA_IPS_XRES = 6147
WIA_IPS_YRES = 6148
WIA_IPS_XSTART = 6149
WIA_IPS_YSTART = 6150
WIA_IPS_XEXTENT = 6151
WIA_IPS_YEXTENT = 6152
WIA_IPS_BRIGHTNESS = 6154
WIA_IPS_CONTRAST = 6155
WIA_IPS_MAX_HORIZONTAL_SIZE = 6165
WIA_IPS_MAX_VERTICAL_SIZE = 6166

# WIA GUIDs for formats
WIA_FORMAT_PNG = "{B96B3CAF-0728-11D3-9D7B-0000F81EF32E}"
WIA_FORMAT_BMP = "{B96B3CAB-0728-11D3-9D7B-0000F81EF32E}"
WIA_FORMAT_JPEG = "{B96B3CAE-0728-11D3-9D7B-0000F81EF32E}"

def list_devices():
    """List all connected WIA scanning devices."""
    logger.info("Querying connected WIA devices...")
    pythoncom.CoInitialize()
    devices = []
    device_manager = None
    info = None
    props = None
    try:
        device_manager = win32com.client.Dispatch("WIA.DeviceManager")
        for info in device_manager.DeviceInfos:
            try:
                props = info.Properties
                device_type = props("Type").Value
                # Type 1 represents scanners (checks both WIA 1.0 and 2.0)
                if is_scanner_device(device_type):
                    dev_name = props("Name").Value
                    dev_id = info.DeviceID
                    logger.info("Found scanner: %s (ID: %s)", dev_name, dev_id)
                    devices.append({
                        "id": dev_id,
                        "name": dev_name,
                        "description": props("Description").Value if "Description" in [p.Name for p in props] else ""
                    })
            except Exception as e:
                logger.warning("Failed to read WIA device properties: %s", e)
                continue
    except Exception as e:
        logger.error("Error accessing WIA DeviceManager: %s", e, exc_info=True)
    finally:
        props = None
        info = None
        device_manager = None
        import gc
        gc.collect()
        pythoncom.CoUninitialize()
    logger.info("Device query complete. Found %d scanner(s).", len(devices))
    return devices

def find_property(properties, prop_id):
    """Find a WIA Property object by its PropertyID."""
    try:
        for p in properties:
            if p.PropertyID == prop_id:
                return p
    except Exception as e:
        logger.debug("Error iterating properties for ID %s: %s", prop_id, e)
    return None

def _is_number(val):
    """Return True if val is an int or float (excluding bool)."""
    return isinstance(val, (int, float)) and not isinstance(val, bool)

def _clamp_property_value(prop, prop_id, value):
    """Clamp or snap a value to a WIA property's supported SubType constraints, if exposed."""
    try:
        sub_type = getattr(prop, "SubType", WIA_SUBTYPE_UNSPECIFIED)
    except Exception:
        return value

    if not isinstance(sub_type, int) or isinstance(sub_type, bool):
        return value

    if sub_type == WIA_SUBTYPE_RANGE and _is_number(value):
        try:
            min_val = prop.SubTypeMin
            max_val = prop.SubTypeMax
            step_val = getattr(prop, "SubTypeStep", 1)
        except Exception:
            return value

        if _is_number(min_val) and _is_number(max_val) and min_val <= max_val:
            clamped = max(min_val, min(value, max_val))
            if _is_number(step_val) and step_val > 1:
                clamped = min_val + ((clamped - min_val) // step_val) * step_val
            if isinstance(value, int) and isinstance(clamped, float) and clamped.is_integer():
                clamped = int(clamped)
            if clamped != value:
                logger.warning(
                    "Value %s for property ID %s is outside supported range [%s, %s]; clamping to %s.",
                    value, prop_id, min_val, max_val, clamped
                )
            return clamped

    elif sub_type == WIA_SUBTYPE_LIST:
        try:
            allowed = list(prop.SubTypeValues)
        except Exception:
            return value

        if allowed and value not in allowed:
            if _is_number(value) and all(_is_number(v) for v in allowed):
                closest = min(allowed, key=lambda v: (abs(v - value), -v))
                logger.warning(
                    "Value %s for property ID %s is not in supported values %s; using closest value %s.",
                    value, prop_id, allowed, closest
                )
                return closest

    return value

def get_property_max(properties, prop_id):
    """Return the maximum supported numeric value for a WIA property, if exposed."""
    p = find_property(properties, prop_id)
    if p is None:
        return None
    try:
        sub_type = getattr(p, "SubType", WIA_SUBTYPE_UNSPECIFIED)
        if not isinstance(sub_type, int) or isinstance(sub_type, bool):
            return None
        if sub_type == WIA_SUBTYPE_RANGE:
            max_val = p.SubTypeMax
            if _is_number(max_val):
                return max_val
        elif sub_type == WIA_SUBTYPE_LIST:
            allowed = [v for v in p.SubTypeValues if _is_number(v)]
            if allowed:
                return max(allowed)
    except Exception as e:
        logger.debug("Could not read max constraint for property ID %s: %s", prop_id, e)
    return None

def safe_set_property(properties, prop_id, value):
    """Safely set a WIA property by ID, clamping to supported bounds and logging warnings if unsupported."""
    try:
        p = find_property(properties, prop_id)
        if p:
            try:
                if getattr(p, "IsReadOnly", False) is True:
                    logger.warning("Property ID %s is read-only; skipping.", prop_id)
                    return False
            except Exception:
                pass
            target_value = _clamp_property_value(p, prop_id, value)
            p.Value = target_value
            logger.debug("Successfully set property ID %s to %s", prop_id, target_value)
            return True
        else:
            logger.warning("Property ID %s is not supported by this scanner driver.", prop_id)
            return False
    except Exception as e:
        logger.warning("Could not set property ID %s to %s: %s", prop_id, value, e)
        logger.debug("Property set error details for ID %s:", prop_id, exc_info=True)
        return False

def safe_get_property(properties, prop_id, default=None):
    """Safely read a WIA property value by ID."""
    try:
        p = find_property(properties, prop_id)
        if p is not None:
            val = p.Value
            logger.debug("Read property ID %s: %s", prop_id, val)
            return val
    except Exception as e:
        logger.debug("Failed to read property ID %s: %s", prop_id, e)
    return default

def scan_page(
    output_path,
    device_id=None,
    dpi=300,
    mode="color",
    brightness=0,
    contrast=0,
    document_source=None,
    use_native_dialog=False
):
    """
    Scans a single page and saves it as an image.
    
    Args:
        output_path (str): Target path to save the scanned image (PNG).
        device_id (str): WIA DeviceID of the scanner. If None, uses the first available scanner.
        dpi (int): Scan resolution (DPI).
        mode (str): 'color', 'gray', or 'bw'.
        brightness (int): Brightness offset (-1000 to 1000, usually 0 is default).
        contrast (int): Contrast offset (-1000 to 1000, usually 0 is default).
        document_source (str): 'flatbed' or 'feeder'.
        use_native_dialog (bool): If True, shows the Windows Select & Scan dialog.
        
    Returns:
        str: Absolute path of the scanned image.
    """
    import os
    pythoncom.CoInitialize()
    
    dialog = None
    image = None
    device_manager = None
    device = None
    item = None
    info = None
    props = None
    
    try:
        # Clean up output path
        output_path = os.path.abspath(output_path)
        if os.path.exists(output_path):
            try:
                os.remove(output_path)
            except OSError as e:
                raise RuntimeError(f"Could not remove existing file at {output_path}: {e}")

        # Use native WIA dialogs if requested
        if use_native_dialog:
            dialog = win32com.client.Dispatch("WIA.CommonDialog")
            try:
                # ShowAcquireImage arguments:
                # WiaDeviceType DeviceType, WiaImageIntent Intent, WiaImageBias Bias, BSTR FormatID, VARIANT_BOOL AlwaysTransferFolder, VARIANT_BOOL UserBypassErrorQueue
                image = dialog.ShowAcquireImage(
                    WIA_DEVICE_TYPE_SCANNER, # DeviceType
                    0,                       # Intent (0 = Unspecified)
                    2,                       # Bias (2 = Max quality)
                    WIA_FORMAT_PNG,          # FormatID
                    False,                   # AlwaysTransferFolder
                    True                     # UserBypassErrorQueue
                )
                if image is not None:
                    image.SaveFile(output_path)
                    return output_path
                else:
                    raise RuntimeError("Scan was cancelled or failed to acquire image.")
            except pywintypes.com_error as ce:
                # Error code -2145320939 often means canceled by user
                if ce.hresult == -2145320939:
                    raise RuntimeError("Scan cancelled by user.")
                raise RuntimeError(f"WIA Native Dialog Error: {ce.strerror} (hresult: {ce.hresult})")
            except Exception as e:
                raise RuntimeError(f"Native Dialog Scan failed: {e}")

        # Headless/Programmatic Scan
        device_manager = win32com.client.Dispatch("WIA.DeviceManager")
        device = None

        if device_id:
            for info in device_manager.DeviceInfos:
                if info.DeviceID == device_id:
                    try:
                        device = info.Connect()
                    except Exception as e:
                        raise RuntimeError(f"Failed to connect to scanner with ID '{device_id}': {e}")
                    break
            if not device:
                raise ValueError(f"Scanner with ID '{device_id}' not found.")
        else:
            # Connect to the first scanner found
            for info in device_manager.DeviceInfos:
                try:
                    props = info.Properties
                    device_type = props("Type").Value
                    if is_scanner_device(device_type):
                        device = info.Connect()
                        break
                except Exception:
                    continue
            if not device:
                raise RuntimeError("No WIA scanning devices found. Please ensure your scanner is connected and turned on.")

        # Configure Document Handling / Source
        # Feeder: 1, Flatbed: 2
        if document_source:
            source_val = 2 # default to flatbed
            if document_source.lower() == "feeder":
                source_val = 1
            safe_set_property(device.Properties, WIA_DPS_DOCUMENT_HANDLING_SELECT, source_val)

        if not device.Items or device.Items.Count == 0:
            raise RuntimeError("Connected scanner does not report any scan sources (Items).")

        # Get the scanner sensor item (first child item is the flatbed or active feeder sheet)
        item = device.Items(1)
        props = item.Properties

        # Map color mode
        # Color Intent = 1, Grayscale Intent = 2, B&W (Text) Intent = 4
        mode_value = 1
        if mode == "gray":
            mode_value = 2
        elif mode == "bw":
            mode_value = 4

        # Apply intent/mode and resolutions
        safe_set_property(props, WIA_IPS_CUR_INTENT, mode_value)
        safe_set_property(props, WIA_IPS_XRES, dpi)
        safe_set_property(props, WIA_IPS_YRES, dpi)

        # Reset scan origin to top-left first so driver maximum extents reflect the full bed
        safe_set_property(props, WIA_IPS_XSTART, 0)
        safe_set_property(props, WIA_IPS_YSTART, 0)

        # Compute scan extent (pixels) to cover the full physical area of the page.
        # Prefer the driver's reported pixel maximums at the active resolution (SubTypeMax),
        # falling back to physical bed dimensions (thousandths of an inch) * active DPI.
        max_x_pixels = get_property_max(props, WIA_IPS_XEXTENT)
        max_y_pixels = get_property_max(props, WIA_IPS_YEXTENT)

        actual_xres = safe_get_property(props, WIA_IPS_XRES, dpi)
        actual_yres = safe_get_property(props, WIA_IPS_YRES, dpi)
        x_dpi = actual_xres if (_is_number(actual_xres) and actual_xres > 0) else dpi
        y_dpi = actual_yres if (_is_number(actual_yres) and actual_yres > 0) else dpi

        if max_x_pixels is not None:
            width_pixels = int(max_x_pixels)
        else:
            max_width_inch = (
                safe_get_property(props, WIA_IPS_MAX_HORIZONTAL_SIZE)
                or safe_get_property(device.Properties, WIA_DPS_HORIZONTAL_BED_SIZE)
            )
            width_in = (max_width_inch / 1000.0) if max_width_inch else 8.5
            width_pixels = int(width_in * x_dpi)

        if max_y_pixels is not None:
            height_pixels = int(max_y_pixels)
        else:
            max_height_inch = (
                safe_get_property(props, WIA_IPS_MAX_VERTICAL_SIZE)
                or safe_get_property(device.Properties, WIA_DPS_VERTICAL_BED_SIZE)
            )
            height_in = (max_height_inch / 1000.0) if max_height_inch else 11.0
            height_pixels = int(height_in * y_dpi)

        # Apply scan area
        safe_set_property(props, WIA_IPS_XEXTENT, width_pixels)
        safe_set_property(props, WIA_IPS_YEXTENT, height_pixels)

        # Apply brightness/contrast if supported and non-zero
        if brightness != 0:
            safe_set_property(props, WIA_IPS_BRIGHTNESS, brightness)
        if contrast != 0:
            safe_set_property(props, WIA_IPS_CONTRAST, contrast)

        # Trigger scan silently using Item.Transfer
        try:
            logger.info("Transferring image data from scanner (Format: PNG)...")
            image = item.Transfer(WIA_FORMAT_PNG)
            logger.info("Saving scanned image file to: %s", output_path)
            image.SaveFile(output_path)
            return output_path
        except pywintypes.com_error as ce:
            logger.error("WIA COM Error during silent transfer: %s", ce.strerror, exc_info=True)
            raise RuntimeError(f"WIA COM Error during silent transfer: {ce.strerror} (hresult: {ce.hresult})")
        except Exception as e:
            logger.error("Error transferring image: %s", e, exc_info=True)
            raise RuntimeError(f"Scan failed: {e}")
    finally:
        dialog = None
        image = None
        device_manager = None
        device = None
        item = None
        info = None
        props = None
        import gc
        gc.collect()
        pythoncom.CoUninitialize()

def compile_pdf(image_paths, pdf_output_path, dpi=300):
    """
    Compiles list of image files into a single high-quality PDF.
    
    Args:
        image_paths (list): List of paths to scanned image files.
        pdf_output_path (str): Target PDF file path.
        dpi (int): Resolution of the images for correct PDF scaling.
    """
    logger.info("Initiating PDF compilation for %d pages...", len(image_paths))
    if not image_paths:
        logger.error("No images provided for PDF compilation.")
        raise ValueError("Cannot compile PDF: No images provided.")
    
    opened_images = []
    try:
        for idx, path in enumerate(image_paths, 1):
            logger.debug("Opening page %d: %s", idx, path)
            img = Image.open(path)
            # Ensure images are in RGB mode for standard PDF compatibility
            # PDF writer doesn't support RGBA transparent channel directly
            if img.mode in ("RGBA", "LA", "P"):
                img = img.convert("RGB")
            opened_images.append(img)
            
        # Compile and save
        pdf_output_path = os.path.abspath(pdf_output_path)
        parent_dir = os.path.dirname(pdf_output_path)
        if parent_dir and not os.path.exists(parent_dir):
            os.makedirs(parent_dir, exist_ok=True)
            
        logger.info("Writing combined PDF file to: %s", pdf_output_path)
        opened_images[0].save(
            pdf_output_path,
            save_all=True,
            append_images=opened_images[1:],
            resolution=float(dpi),
            quality=95
        )
        logger.info("PDF compilation successful. Saved to: %s", pdf_output_path)
    except Exception as e:
        logger.error("Failed to compile pages to PDF: %s", e, exc_info=True)
        raise RuntimeError(f"Failed to generate PDF: {e}")
    finally:
        # Close all file handles safely
        for img in opened_images:
            try:
                img.close()
            except Exception:
                pass
