import os
import sys
import pytest
from unittest.mock import patch, MagicMock
from scandesk import cli

# 1. Test CLI List Command
@patch("scandesk.core.list_devices")
def test_cli_list_devices_found(mock_list_devices):
    mock_list_devices.return_value = [
        {"id": "dev_1", "name": "Scanner 1", "description": "Generic Scanner 1"}
    ]
    
    with patch("sys.argv", ["scandesk", "--list"]), pytest.raises(SystemExit) as excinfo:
        cli.main()
        
    assert excinfo.value.code == 0
    mock_list_devices.assert_called_once()

@patch("scandesk.core.list_devices")
def test_cli_list_devices_none_found(mock_list_devices):
    mock_list_devices.return_value = []
    
    with patch("sys.argv", ["scandesk", "--list"]), pytest.raises(SystemExit) as excinfo:
        cli.main()
        
    assert excinfo.value.code == 0
    mock_list_devices.assert_called_once()

# 2. Test CLI WebUI Command
@patch("subprocess.run")
@patch("os.path.exists")
def test_cli_webui(mock_exists, mock_run):
    mock_exists.return_value = True
    
    # We patch run_webui inside cli to make it testable, or just let run_webui execute and mock subprocess
    with patch("sys.argv", ["scandesk", "--webui"]), pytest.raises(SystemExit) as excinfo:
        cli.main()
        
    assert excinfo.value.code == 0
    mock_run.assert_called_once()

# 3. Test CLI Native Scan Command
@patch("scandesk.core.scan_page")
@patch("scandesk.core.compile_pdf")
@patch("os.path.exists")
@patch("os.remove")
def test_cli_native_scan(mock_remove, mock_exists, mock_compile, mock_scan, tmp_path):
    mock_scan.return_value = os.path.abspath("temp_scan_page.png")
    mock_exists.return_value = True
    
    output_pdf = os.path.join(tmp_path, "out.pdf")
    
    with patch("sys.argv", ["scandesk", "--native", "--output", output_pdf]):
        cli.main()
        
    mock_scan.assert_called_once_with(
        output_path=os.path.abspath("temp_scan_page.png"),
        use_native_dialog=True
    )
    mock_compile.assert_called_once_with([os.path.abspath("temp_scan_page.png")], output_pdf, dpi=300)
    mock_remove.assert_called_once_with(os.path.abspath("temp_scan_page.png"))

# 4. Test CLI Silent Scan Command
@patch("scandesk.core.scan_page")
@patch("scandesk.core.compile_pdf")
@patch("os.path.exists")
@patch("os.remove")
def test_cli_silent_scan(mock_remove, mock_exists, mock_compile, mock_scan, tmp_path):
    mock_scan.return_value = os.path.abspath("temp_scan_page.png")
    mock_exists.return_value = True
    
    output_pdf = os.path.join(tmp_path, "out.pdf")
    
    with patch("sys.argv", [
        "scandesk", "--silent",
        "--output", output_pdf,
        "--dpi", "150",
        "--mode", "gray",
        "--source", "feeder",
        "--brightness", "10",
        "--contrast", "-5",
        "--device-id", "some_device_id"
    ]):
        cli.main()
        
    mock_scan.assert_called_once_with(
        output_path=os.path.abspath("temp_scan_page.png"),
        device_id="some_device_id",
        dpi=150,
        mode="gray",
        brightness=10,
        contrast=-5,
        document_source="feeder",
        use_native_dialog=False
    )
    mock_compile.assert_called_once_with([os.path.abspath("temp_scan_page.png")], output_pdf, dpi=150)
    mock_remove.assert_called_once_with(os.path.abspath("temp_scan_page.png"))

# 5. Test CLI Error Handling
@patch("scandesk.core.scan_page")
@patch("os.path.exists")
@patch("os.remove")
def test_cli_error_cleanup(mock_remove, mock_exists, mock_scan):
    # Simulate scanning error
    mock_scan.side_effect = Exception("Hardware malfunction")
    mock_exists.return_value = True
    
    with patch("sys.argv", ["scandesk", "--native"]), pytest.raises(SystemExit) as excinfo:
        cli.main()
        
    assert excinfo.value.code == 1
    mock_remove.assert_called_once_with(os.path.abspath("temp_scan_page.png"))

# --- Additional tests to cover cli.py edge cases ---

@patch("subprocess.run")
@patch("os.path.exists")
def test_cli_webui_app_not_found(mock_exists, mock_run):
    # App path does not exist, check run_webui raises SystemExit(1)
    mock_exists.return_value = False
    with pytest.raises(SystemExit) as excinfo:
        cli.run_webui()
    assert excinfo.value.code == 1
    mock_run.assert_not_called()

@patch("subprocess.run")
@patch("os.path.exists")
def test_cli_webui_keyboard_interrupt(mock_exists, mock_run):
    # Subprocess.run raises KeyboardInterrupt
    mock_exists.return_value = True
    mock_run.side_effect = KeyboardInterrupt()
    
    # Should not raise exception, just print and exit
    cli.run_webui()

@patch("subprocess.run")
@patch("os.path.exists")
def test_cli_webui_exception(mock_exists, mock_run):
    # Subprocess.run raises general Exception
    mock_exists.return_value = True
    mock_run.side_effect = Exception("Subprocess launch error")
    
    # Should not raise exception, just print and exit
    cli.run_webui()

@patch("scandesk.core.scan_page")
@patch("os.path.exists")
def test_cli_main_scan_returns_none(mock_exists, mock_scan):
    # scan_page returns None or file doesn't exist
    mock_scan.return_value = None
    mock_exists.return_value = False
    
    with patch("sys.argv", ["scandesk", "--native"]), pytest.raises(SystemExit) as excinfo:
        cli.main()
    assert excinfo.value.code == 1

@patch("scandesk.core.scan_page")
@patch("scandesk.core.compile_pdf")
@patch("os.path.exists")
@patch("os.remove")
def test_cli_main_remove_fails(mock_remove, mock_exists, mock_compile, mock_scan, tmp_path):
    # Scan completes but temporary file removal fails
    mock_scan.return_value = os.path.abspath("temp_scan_page.png")
    mock_exists.return_value = True
    mock_remove.side_effect = OSError("Access denied")
    
    output_pdf = os.path.join(tmp_path, "out.pdf")
    
    with patch("sys.argv", ["scandesk", "--native", "--output", output_pdf]):
        cli.main()
        
    mock_remove.assert_called_once()  # Should try to remove but handle OS exception cleanly

@patch("scandesk.core.scan_page")
@patch("os.path.exists")
@patch("os.remove")
def test_cli_main_cleanup_remove_fails(mock_remove, mock_exists, mock_scan):
    # Scan fails, cleanup attempts remove, but remove fails
    mock_scan.side_effect = Exception("Hardware issue")
    mock_exists.return_value = True
    mock_remove.side_effect = OSError("Access denied")
    
    with patch("sys.argv", ["scandesk", "--native"]), pytest.raises(SystemExit) as excinfo:
        cli.main()
    assert excinfo.value.code == 1
    mock_remove.assert_called_once()
