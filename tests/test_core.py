import os
import pytest
from unittest.mock import MagicMock, patch
from PIL import Image
import pywintypes
from scandesk import core

# 1. Test WIA Device Type Checks
def test_is_scanner_device():
    # WIA 1.0 Scanner type (1)
    assert core.is_scanner_device(1) is True
    # WIA 1.0 Camera type (2)
    assert core.is_scanner_device(2) is False
    
    # WIA 2.0 Scanner type (0x00010002 -> 65538)
    assert core.is_scanner_device(65538) is True
    # WIA 2.0 Camera type (0x00020002 -> 131074)
    assert core.is_scanner_device(131074) is False

# 2. Test Property Lookups
def test_find_property():
    mock_prop1 = MagicMock()
    mock_prop1.PropertyID = 100
    mock_prop2 = MagicMock()
    mock_prop2.PropertyID = 200
    
    props = [mock_prop1, mock_prop2]
    
    # Matching property found
    assert core.find_property(props, 100) == mock_prop1
    assert core.find_property(props, 200) == mock_prop2
    # Non-matching property
    assert core.find_property(props, 300) is None

def test_safe_set_property():
    mock_prop = MagicMock()
    mock_prop.PropertyID = 100
    props = [mock_prop]
    
    # Test setting existing property
    assert core.safe_set_property(props, 100, "test_val") is True
    assert mock_prop.Value == "test_val"
    
    # Test setting missing property
    assert core.safe_set_property(props, 200, "no_val") is False

def test_safe_get_property():
    mock_prop = MagicMock()
    mock_prop.PropertyID = 100
    mock_prop.Value = "read_val"
    props = [mock_prop]
    
    # Read existing property
    assert core.safe_get_property(props, 100) == "read_val"
    # Read missing property
    assert core.safe_get_property(props, 200, default="default_val") == "default_val"

# 3. Test Device Listing with COM Mocks
@patch("win32com.client.Dispatch")
@patch("pythoncom.CoInitialize")
@patch("pythoncom.CoUninitialize")
def test_list_devices(mock_co_uninit, mock_co_init, mock_dispatch):
    # Mock Device Manager and Device Infos
    mock_dm = MagicMock()
    mock_dispatch.return_value = mock_dm
    
    # Mock Scanner Info (WIA 2.0 type 65538)
    mock_scanner_info = MagicMock()
    mock_scanner_info.DeviceID = "scanner_id_1"
    mock_scanner_props = MagicMock()
    mock_scanner_props.return_value = MagicMock(Value=65538) # Type property
    mock_scanner_name = MagicMock()
    mock_scanner_name.return_value = MagicMock(Value="Generic Test Scanner") # Name property
    mock_scanner_desc = MagicMock()
    mock_scanner_desc.return_value = MagicMock(Value="Generic Scan Driver") # Desc property
    
    def scanner_prop_side_effect(name):
        if name == "Type": return mock_scanner_props()
        if name == "Name": return mock_scanner_name()
        if name == "Description": return mock_scanner_desc()
        raise KeyError()
    mock_scanner_info.Properties.side_effect = scanner_prop_side_effect
    
    # Mock Camera Info (WIA 2.0 type 131074 - camera, should be filtered out)
    mock_camera_info = MagicMock()
    mock_camera_info.DeviceID = "camera_id_1"
    mock_camera_props = MagicMock()
    mock_camera_props.return_value = MagicMock(Value=131074)
    mock_camera_info.Properties.side_effect = lambda name: mock_camera_props() if name == "Type" else KeyError()
    
    mock_dm.DeviceInfos = [mock_scanner_info, mock_camera_info]
    
    devices = core.list_devices()
    
    # Verify only the scanner was returned
    assert len(devices) == 1
    assert devices[0]["id"] == "scanner_id_1"
    assert devices[0]["name"] == "Generic Test Scanner"
    
    mock_co_init.assert_called_once()
    mock_co_uninit.assert_called_once()

# 4. Test Scan Page Function (Native Dialog Mode)
@patch("win32com.client.Dispatch")
@patch("pythoncom.CoInitialize")
@patch("pythoncom.CoUninitialize")
def test_scan_page_native_success(mock_co_uninit, mock_co_init, mock_dispatch, tmp_path):
    # Mock WIA CommonDialog and image acquisition
    mock_dialog = MagicMock()
    mock_dispatch.return_value = mock_dialog
    
    mock_image = MagicMock()
    mock_dialog.ShowAcquireImage.return_value = mock_image
    
    output_file = os.path.join(tmp_path, "test_scan.png")
    
    scanned_path = core.scan_page(output_file, use_native_dialog=True)
    
    assert scanned_path == os.path.abspath(output_file)
    mock_image.SaveFile.assert_called_once_with(os.path.abspath(output_file))

@patch("win32com.client.Dispatch")
@patch("pythoncom.CoInitialize")
@patch("pythoncom.CoUninitialize")
def test_scan_page_native_cancelled(mock_co_uninit, mock_co_init, mock_dispatch, tmp_path):
    mock_dialog = MagicMock()
    mock_dispatch.return_value = mock_dialog
    
    # Mock pywintypes.com_error for cancel (-2145320939 is the WIA cancel code)
    com_error = pywintypes.com_error(-2145320939, "User cancelled WIA dialog", None, None)
    mock_dialog.ShowAcquireImage.side_effect = com_error
    
    output_file = os.path.join(tmp_path, "test_scan.png")
    
    with pytest.raises(RuntimeError, match="Scan cancelled by user."):
        core.scan_page(output_file, use_native_dialog=True)

# 5. Test PDF Compilation Function
def test_compile_pdf(tmp_path):
    # Create two temporary test images
    img1_path = os.path.join(tmp_path, "page1.png")
    img2_path = os.path.join(tmp_path, "page2.png")
    
    img1 = Image.new("RGB", (100, 100), color="red")
    img2 = Image.new("RGB", (100, 100), color="blue")
    img1.save(img1_path)
    img2.save(img2_path)
    
    pdf_output = os.path.join(tmp_path, "output.pdf")
    
    # Compile
    core.compile_pdf([img1_path, img2_path], pdf_output, dpi=150)
    
    # Verify PDF was created and exists on disk
    assert os.path.exists(pdf_output) is True
    assert os.path.getsize(pdf_output) > 0
    
    # Check that PDF has correct PDF header signature
    with open(pdf_output, "rb") as f:
        header = f.read(5)
    assert header == b"%PDF-"

# --- Additional tests to cover core.py edge cases ---

@patch("win32com.client.Dispatch")
@patch("pythoncom.CoInitialize")
@patch("pythoncom.CoUninitialize")
def test_list_devices_property_error(mock_co_uninit, mock_co_init, mock_dispatch):
    # Test list_devices when property lookup raises an exception
    mock_dm = MagicMock()
    mock_dispatch.return_value = mock_dm
    
    mock_info = MagicMock()
    mock_info.Properties.side_effect = Exception("COM Property lookup failed")
    mock_dm.DeviceInfos = [mock_info]
    
    devices = core.list_devices()
    assert len(devices) == 0

@patch("win32com.client.Dispatch")
@patch("pythoncom.CoInitialize")
@patch("pythoncom.CoUninitialize")
def test_list_devices_dispatch_error(mock_co_uninit, mock_co_init, mock_dispatch):
    # Test list_devices when win32com Dispatch fails
    mock_dispatch.side_effect = Exception("COM dispatch failed")
    devices = core.list_devices()
    assert len(devices) == 0

def test_find_property_exception():
    # Test find_property when properties object raises exception during iteration
    mock_props = MagicMock()
    mock_props.__iter__.side_effect = Exception("Iteration failed")
    assert core.find_property(mock_props, 100) is None

def test_safe_set_property_exception():
    # Test safe_set_property when property setter throws exception
    mock_prop = MagicMock()
    mock_prop.PropertyID = 100
    # Make Value assignment raise exception
    type(mock_prop).Value = property(
        fget=lambda self: "val",
        fset=lambda self, val: exec('raise Exception("Write failed")')
    )
    
    assert core.safe_set_property([mock_prop], 100, "new_val") is False

def test_safe_set_property_range_clamping():
    mock_prop = MagicMock()
    mock_prop.PropertyID = core.WIA_IPS_YEXTENT
    mock_prop.IsReadOnly = False
    mock_prop.SubType = core.WIA_SUBTYPE_RANGE
    mock_prop.SubTypeMin = 1
    mock_prop.SubTypeMax = 3507
    mock_prop.SubTypeStep = 1

    # Above max clamps to SubTypeMax
    assert core.safe_set_property([mock_prop], core.WIA_IPS_YEXTENT, 3510) is True
    assert mock_prop.Value == 3507

    # Below min clamps to SubTypeMin
    assert core.safe_set_property([mock_prop], core.WIA_IPS_YEXTENT, 0) is True
    assert mock_prop.Value == 1

    # Step alignment
    mock_prop.SubTypeMin = 0
    mock_prop.SubTypeMax = 100
    mock_prop.SubTypeStep = 10
    assert core.safe_set_property([mock_prop], core.WIA_IPS_YEXTENT, 77) is True
    assert mock_prop.Value == 70

def test_safe_set_property_list_snapping():
    mock_prop = MagicMock()
    mock_prop.PropertyID = core.WIA_IPS_XRES
    mock_prop.IsReadOnly = False
    mock_prop.SubType = core.WIA_SUBTYPE_LIST
    mock_prop.SubTypeValues = [75, 100, 150, 200, 300, 600]

    # Unsupported 1200 DPI snaps to closest supported (600)
    assert core.safe_set_property([mock_prop], core.WIA_IPS_XRES, 1200) is True
    assert mock_prop.Value == 600

    # Supported value stays unchanged
    assert core.safe_set_property([mock_prop], core.WIA_IPS_XRES, 300) is True
    assert mock_prop.Value == 300

def test_safe_set_property_read_only():
    mock_prop = MagicMock()
    mock_prop.PropertyID = 100
    mock_prop.IsReadOnly = True
    assert core.safe_set_property([mock_prop], 100, 42) is False

def test_get_property_max():
    range_prop = MagicMock(
        PropertyID=core.WIA_IPS_YEXTENT,
        SubType=core.WIA_SUBTYPE_RANGE,
        SubTypeMax=3507
    )
    list_prop = MagicMock(
        PropertyID=core.WIA_IPS_XRES,
        SubType=core.WIA_SUBTYPE_LIST,
        SubTypeValues=[75, 150, 300, 600]
    )
    unspec_prop = MagicMock(
        PropertyID=999,
        SubType=core.WIA_SUBTYPE_UNSPECIFIED
    )
    props = [range_prop, list_prop, unspec_prop]

    assert core.get_property_max(props, core.WIA_IPS_YEXTENT) == 3507
    assert core.get_property_max(props, core.WIA_IPS_XRES) == 600
    assert core.get_property_max(props, 999) is None
    assert core.get_property_max(props, 12345) is None

@patch("win32com.client.Dispatch")
@patch("pythoncom.CoInitialize")
@patch("pythoncom.CoUninitialize")
def test_scan_page_headless_uses_subtype_max_and_clamps_dpi(mock_co_uninit, mock_co_init, mock_dispatch, tmp_path):
    """Simulate a scanner driver without WIA 2.0 max size properties."""
    mock_dm = MagicMock()
    mock_dispatch.return_value = mock_dm

    mock_info = MagicMock()
    mock_info.DeviceID = "scanner_1"
    mock_device = MagicMock()
    mock_device.Properties = []
    mock_info.Connect.return_value = mock_device
    mock_dm.DeviceInfos = [mock_info]

    mock_item = MagicMock()
    mock_device.Items = MagicMock(Count=1)
    mock_device.Items.return_value = mock_item

    mock_intent = MagicMock(PropertyID=core.WIA_IPS_CUR_INTENT, IsReadOnly=False, SubType=core.WIA_SUBTYPE_FLAG)
    mock_xres = MagicMock(PropertyID=core.WIA_IPS_XRES, IsReadOnly=False, SubType=core.WIA_SUBTYPE_LIST, SubTypeValues=[75, 150, 300, 600])
    mock_yres = MagicMock(PropertyID=core.WIA_IPS_YRES, IsReadOnly=False, SubType=core.WIA_SUBTYPE_LIST, SubTypeValues=[75, 150, 300, 600])
    mock_xstart = MagicMock(PropertyID=core.WIA_IPS_XSTART, IsReadOnly=False, SubType=core.WIA_SUBTYPE_RANGE, SubTypeMin=0, SubTypeMax=5000, SubTypeStep=1)
    mock_ystart = MagicMock(PropertyID=core.WIA_IPS_YSTART, IsReadOnly=False, SubType=core.WIA_SUBTYPE_RANGE, SubTypeMin=0, SubTypeMax=7000, SubTypeStep=1)
    mock_xextent = MagicMock(PropertyID=core.WIA_IPS_XEXTENT, IsReadOnly=False, SubType=core.WIA_SUBTYPE_RANGE, SubTypeMin=1, SubTypeMax=5096, SubTypeStep=1)
    mock_yextent = MagicMock(PropertyID=core.WIA_IPS_YEXTENT, IsReadOnly=False, SubType=core.WIA_SUBTYPE_RANGE, SubTypeMin=1, SubTypeMax=7014, SubTypeStep=1)

    mock_item.Properties = [
        mock_intent, mock_xres, mock_yres,
        mock_xstart, mock_ystart, mock_xextent, mock_yextent
    ]

    mock_image = MagicMock()
    mock_item.Transfer.return_value = mock_image

    output_file = os.path.join(tmp_path, "test_scan.png")
    core.scan_page(output_file, device_id="scanner_1", dpi=1200, mode="color", use_native_dialog=False)

    # DPI 1200 clamped to scanner's max 600, and extents set to exact SubTypeMax values
    assert mock_xres.Value == 600
    assert mock_yres.Value == 600
    assert mock_xstart.Value == 0
    assert mock_ystart.Value == 0
    assert mock_xextent.Value == 5096
    assert mock_yextent.Value == 7014

@patch("win32com.client.Dispatch")
@patch("pythoncom.CoInitialize")
@patch("pythoncom.CoUninitialize")
def test_scan_page_headless_uses_device_bed_size_fallback(mock_co_uninit, mock_co_init, mock_dispatch, tmp_path):
    """Fallback to WIA 1.0 device bed size properties when SubTypeMax and WIA 2.0 max size are absent."""
    mock_dm = MagicMock()
    mock_dispatch.return_value = mock_dm

    mock_info = MagicMock()
    mock_info.DeviceID = "wia1_scanner"
    mock_device = MagicMock()
    mock_device.Properties = [
        MagicMock(PropertyID=core.WIA_DPS_HORIZONTAL_BED_SIZE, Value=8500),
        MagicMock(PropertyID=core.WIA_DPS_VERTICAL_BED_SIZE, Value=11690),
    ]
    mock_info.Connect.return_value = mock_device
    mock_dm.DeviceInfos = [mock_info]

    mock_item = MagicMock()
    mock_device.Items = MagicMock(Count=1)
    mock_device.Items.return_value = mock_item

    mock_xres = MagicMock(PropertyID=core.WIA_IPS_XRES)
    mock_yres = MagicMock(PropertyID=core.WIA_IPS_YRES)
    mock_xextent = MagicMock(PropertyID=core.WIA_IPS_XEXTENT)
    mock_yextent = MagicMock(PropertyID=core.WIA_IPS_YEXTENT)
    mock_item.Properties = [mock_xres, mock_yres, mock_xextent, mock_yextent]

    mock_image = MagicMock()
    mock_item.Transfer.return_value = mock_image

    output_file = os.path.join(tmp_path, "wia1_scan.png")
    core.scan_page(output_file, device_id="wia1_scanner", dpi=300, use_native_dialog=False)

    assert mock_xextent.Value == 2550
    assert mock_yextent.Value == 3507

def test_safe_get_property_exception():
    # Test safe_get_property when property getter throws exception
    mock_prop = MagicMock()
    mock_prop.PropertyID = 100
    # Make Value read raise exception
    type(mock_prop).Value = property(
        fget=lambda self: exec('raise Exception("Read failed")')
    )
    
    assert core.safe_get_property([mock_prop], 100, default="fallback") == "fallback"

@patch("win32com.client.Dispatch")
@patch("pythoncom.CoInitialize")
@patch("pythoncom.CoUninitialize")
def test_scan_page_native_returns_none(mock_co_uninit, mock_co_init, mock_dispatch, tmp_path):
    # Native Scan returns None image
    mock_dialog = MagicMock()
    mock_dispatch.return_value = mock_dialog
    mock_dialog.ShowAcquireImage.return_value = None
    
    output_file = os.path.join(tmp_path, "test_scan.png")
    with pytest.raises(RuntimeError, match="Scan was cancelled or failed to acquire image."):
        core.scan_page(output_file, use_native_dialog=True)

@patch("win32com.client.Dispatch")
@patch("pythoncom.CoInitialize")
@patch("pythoncom.CoUninitialize")
def test_scan_page_native_generic_error(mock_co_uninit, mock_co_init, mock_dispatch, tmp_path):
    # Native Scan throws generic exception
    mock_dialog = MagicMock()
    mock_dispatch.return_value = mock_dialog
    mock_dialog.ShowAcquireImage.side_effect = Exception("Generic acquisition error")
    
    output_file = os.path.join(tmp_path, "test_scan.png")
    with pytest.raises(RuntimeError, match="Native Dialog Scan failed: Generic acquisition error"):
        core.scan_page(output_file, use_native_dialog=True)

@patch("os.path.exists")
@patch("os.remove")
def test_scan_page_delete_failure(mock_remove, mock_exists, tmp_path):
    # File exists but cannot be deleted
    mock_exists.return_value = True
    mock_remove.side_effect = OSError("Permission denied")
    
    output_file = os.path.join(tmp_path, "test_scan.png")
    with pytest.raises(RuntimeError, match="Could not remove existing file at"):
        core.scan_page(output_file, use_native_dialog=True)

@patch("win32com.client.Dispatch")
@patch("pythoncom.CoInitialize")
@patch("pythoncom.CoUninitialize")
def test_scan_page_headless_no_scanners(mock_co_uninit, mock_co_init, mock_dispatch, tmp_path):
    # Headless scan with no connected scanner devices
    mock_dm = MagicMock()
    mock_dispatch.return_value = mock_dm
    mock_dm.DeviceInfos = [] # Empty list of devices
    
    output_file = os.path.join(tmp_path, "test_scan.png")
    with pytest.raises(RuntimeError, match="No WIA scanning devices found."):
        core.scan_page(output_file, device_id=None, use_native_dialog=False)

@patch("win32com.client.Dispatch")
@patch("pythoncom.CoInitialize")
@patch("pythoncom.CoUninitialize")
def test_scan_page_headless_by_id_not_found(mock_co_uninit, mock_co_init, mock_dispatch, tmp_path):
    # Headless scan requesting specific device ID which doesn't exist
    mock_dm = MagicMock()
    mock_dispatch.return_value = mock_dm
    mock_info = MagicMock()
    mock_info.DeviceID = "scanner_1"
    mock_dm.DeviceInfos = [mock_info]
    
    output_file = os.path.join(tmp_path, "test_scan.png")
    with pytest.raises(ValueError, match="Scanner with ID 'non_existent' not found."):
        core.scan_page(output_file, device_id="non_existent", use_native_dialog=False)

@patch("win32com.client.Dispatch")
@patch("pythoncom.CoInitialize")
@patch("pythoncom.CoUninitialize")
def test_scan_page_headless_by_id_connect_error(mock_co_uninit, mock_co_init, mock_dispatch, tmp_path):
    # Headless scan ID connects but throws exception
    mock_dm = MagicMock()
    mock_dispatch.return_value = mock_dm
    mock_info = MagicMock()
    mock_info.DeviceID = "scanner_1"
    mock_info.Connect.side_effect = Exception("Hardware timeout")
    mock_dm.DeviceInfos = [mock_info]
    
    output_file = os.path.join(tmp_path, "test_scan.png")
    with pytest.raises(RuntimeError, match="Failed to connect to scanner with ID 'scanner_1': Hardware timeout"):
        core.scan_page(output_file, device_id="scanner_1", use_native_dialog=False)

@patch("win32com.client.Dispatch")
@patch("pythoncom.CoInitialize")
@patch("pythoncom.CoUninitialize")
def test_scan_page_headless_success(mock_co_uninit, mock_co_init, mock_dispatch, tmp_path):
    # Full programmatic scan path success
    mock_dm = MagicMock()
    mock_dispatch.return_value = mock_dm
    
    # Mock scanner device
    mock_info = MagicMock()
    mock_info.DeviceID = "scanner_1"
    mock_props = MagicMock()
    mock_props.return_value = MagicMock(Value=1) # WIA Scanner DeviceType
    mock_info.Properties.side_effect = lambda name: mock_props() if name == "Type" else KeyError()
    
    mock_device = MagicMock()
    mock_info.Connect.return_value = mock_device
    mock_dm.DeviceInfos = [mock_info]
    
    # Mock items (sensors)
    mock_item = MagicMock()
    mock_device.Items = MagicMock(Count=1)
    mock_device.Items.return_value = mock_item
    mock_device.Items.Count = 1
    mock_device.Items.return_value = mock_item
    
    # Set properties lookup mock
    mock_intent_prop = MagicMock(PropertyID=core.WIA_IPS_CUR_INTENT)
    mock_xres_prop = MagicMock(PropertyID=core.WIA_IPS_XRES)
    mock_yres_prop = MagicMock(PropertyID=core.WIA_IPS_YRES)
    mock_xstart_prop = MagicMock(PropertyID=core.WIA_IPS_XSTART)
    mock_ystart_prop = MagicMock(PropertyID=core.WIA_IPS_YSTART)
    mock_xextent_prop = MagicMock(PropertyID=core.WIA_IPS_XEXTENT)
    mock_yextent_prop = MagicMock(PropertyID=core.WIA_IPS_YEXTENT)
    mock_brightness_prop = MagicMock(PropertyID=core.WIA_IPS_BRIGHTNESS)
    mock_contrast_prop = MagicMock(PropertyID=core.WIA_IPS_CONTRAST)
    mock_max_h_prop = MagicMock(PropertyID=core.WIA_IPS_MAX_HORIZONTAL_SIZE, Value=8500)
    mock_max_v_prop = MagicMock(PropertyID=core.WIA_IPS_MAX_VERTICAL_SIZE, Value=11000)
    
    mock_item.Properties = [
        mock_intent_prop, mock_xres_prop, mock_yres_prop,
        mock_xstart_prop, mock_ystart_prop, mock_xextent_prop, mock_yextent_prop,
        mock_brightness_prop, mock_contrast_prop, mock_max_h_prop, mock_max_v_prop
    ]
    
    # Mock image transfer and save
    mock_image = MagicMock()
    mock_item.Transfer.return_value = mock_image
    
    output_file = os.path.join(tmp_path, "test_scan.png")
    
    # Call core.scan_page
    scanned_path = core.scan_page(
        output_file,
        device_id="scanner_1",
        dpi=150,
        mode="gray",
        brightness=10,
        contrast=-5,
        document_source="feeder",
        use_native_dialog=False
    )
    
    assert scanned_path == os.path.abspath(output_file)
    mock_item.Transfer.assert_called_once_with(core.WIA_FORMAT_PNG)
    mock_image.SaveFile.assert_called_once_with(os.path.abspath(output_file))

@patch("win32com.client.Dispatch")
@patch("pythoncom.CoInitialize")
@patch("pythoncom.CoUninitialize")
def test_scan_page_headless_no_items(mock_co_uninit, mock_co_init, mock_dispatch, tmp_path):
    # Headless scan where device has no items
    mock_dm = MagicMock()
    mock_dispatch.return_value = mock_dm
    
    mock_info = MagicMock()
    mock_info.DeviceID = "scanner_1"
    mock_props = MagicMock()
    mock_props.return_value = MagicMock(Value=1)
    mock_info.Properties.side_effect = lambda name: mock_props() if name == "Type" else KeyError()
    
    mock_device = MagicMock()
    mock_device.Items = MagicMock(Count=0)
    mock_info.Connect.return_value = mock_device
    mock_dm.DeviceInfos = [mock_info]
    
    output_file = os.path.join(tmp_path, "test_scan.png")
    with pytest.raises(RuntimeError, match="Connected scanner does not report any scan sources"):
        core.scan_page(output_file, device_id="scanner_1", use_native_dialog=False)

@patch("win32com.client.Dispatch")
@patch("pythoncom.CoInitialize")
@patch("pythoncom.CoUninitialize")
def test_scan_page_headless_com_error(mock_co_uninit, mock_co_init, mock_dispatch, tmp_path):
    # Headless scan item transfer throws COM error
    mock_dm = MagicMock()
    mock_dispatch.return_value = mock_dm
    
    mock_info = MagicMock()
    mock_info.DeviceID = "scanner_1"
    mock_props = MagicMock()
    mock_props.return_value = MagicMock(Value=1)
    mock_info.Properties.side_effect = lambda name: mock_props() if name == "Type" else KeyError()
    
    mock_device = MagicMock()
    mock_info.Connect.return_value = mock_device
    mock_dm.DeviceInfos = [mock_info]
    
    mock_item = MagicMock()
    mock_device.Items = MagicMock(Count=1)
    mock_device.Items.return_value = mock_item
    mock_item.Properties = []
    
    # COM error raise
    com_error = pywintypes.com_error(-2147024809, "The parameter is incorrect", None, None)
    mock_item.Transfer.side_effect = com_error
    
    output_file = os.path.join(tmp_path, "test_scan.png")
    with pytest.raises(RuntimeError, match="WIA COM Error during silent transfer"):
        core.scan_page(output_file, device_id="scanner_1", use_native_dialog=False)

@patch("win32com.client.Dispatch")
@patch("pythoncom.CoInitialize")
@patch("pythoncom.CoUninitialize")
def test_scan_page_headless_generic_error(mock_co_uninit, mock_co_init, mock_dispatch, tmp_path):
    # Headless scan item transfer throws general exception
    mock_dm = MagicMock()
    mock_dispatch.return_value = mock_dm
    
    mock_info = MagicMock()
    mock_info.DeviceID = "scanner_1"
    mock_props = MagicMock()
    mock_props.return_value = MagicMock(Value=1)
    mock_info.Properties.side_effect = lambda name: mock_props() if name == "Type" else KeyError()
    
    mock_device = MagicMock()
    mock_info.Connect.return_value = mock_device
    mock_dm.DeviceInfos = [mock_info]
    
    mock_item = MagicMock()
    mock_device.Items = MagicMock(Count=1)
    mock_device.Items.return_value = mock_item
    mock_item.Properties = []
    
    mock_item.Transfer.side_effect = Exception("USB Disconnect")
    
    output_file = os.path.join(tmp_path, "test_scan.png")
    with pytest.raises(RuntimeError, match="Scan failed: USB Disconnect"):
        core.scan_page(output_file, device_id="scanner_1", use_native_dialog=False)

# --- compile_pdf edge cases ---

def test_compile_pdf_empty_list():
    # Empty image list
    with pytest.raises(ValueError, match="Cannot compile PDF: No images provided."):
        core.compile_pdf([], "output.pdf")

def test_compile_pdf_rgba_mode_conversion(tmp_path):
    # Compile with RGBA, LA, P mode images to ensure conversion to RGB works
    rgba_path = os.path.join(tmp_path, "rgba_test.png")
    la_path = os.path.join(tmp_path, "la_test.png")
    p_path = os.path.join(tmp_path, "p_test.png")
    
    img_rgba = Image.new("RGBA", (50, 50), color=(255, 0, 0, 128))
    img_la = Image.new("LA", (50, 50), color=(128, 128))
    img_p = Image.new("P", (50, 50))
    
    img_rgba.save(rgba_path)
    img_la.save(la_path)
    img_p.save(p_path)
    
    output_pdf = os.path.join(tmp_path, "rgba_output.pdf")
    core.compile_pdf([rgba_path, la_path, p_path], output_pdf)
    
    assert os.path.exists(output_pdf) is True

def test_compile_pdf_creates_parent_dir(tmp_path):
    # PDF output path in nested directory that doesn't exist yet
    img_path = os.path.join(tmp_path, "page.png")
    Image.new("RGB", (10, 10)).save(img_path)
    
    nested_pdf_output = os.path.join(tmp_path, "nested_dir", "sub_dir", "output.pdf")
    core.compile_pdf([img_path], nested_pdf_output)
    
    assert os.path.exists(nested_pdf_output) is True

def test_compile_pdf_save_exception(tmp_path):
    # Test exception thrown during save
    img_path = os.path.join(tmp_path, "page.png")
    Image.new("RGB", (10, 10)).save(img_path)
    
    # Mock first image save method to raise exception
    with patch("PIL.Image.Image.save", side_effect=Exception("Disk Full")):
        with pytest.raises(RuntimeError, match="Failed to generate PDF: Disk Full"):
            core.compile_pdf([img_path], "output.pdf")

def test_compile_pdf_close_exception(tmp_path):
    # Test close method throwing exception is handled safely
    img_path = os.path.join(tmp_path, "page.png")
    Image.new("RGB", (10, 10)).save(img_path)
    
    output_pdf = os.path.join(tmp_path, "output.pdf")
    
    with patch("PIL.Image.Image.close", side_effect=Exception("Failed to release lock")):
        # Should complete successfully without raising close error
        core.compile_pdf([img_path], output_pdf)
        assert os.path.exists(output_pdf) is True
