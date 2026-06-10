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
