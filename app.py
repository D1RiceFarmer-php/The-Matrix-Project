"""
Universal USB Diagnostic Tool
Windows 10/11 + Python + Flask

Scans Windows Plug-and-Play information using built-in PowerShell/CIM.
No custom USB drivers are installed. Run with: py app.py
"""
from flask import Flask, jsonify, render_template, request, Response
from datetime import datetime
import subprocess
import json
import csv
import io
import re
import platform

app = Flask(__name__)

# PowerShell reads Windows Plug-and-Play data. This is read-only.
POWERSHELL_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
$devices = Get-CimInstance Win32_PnPEntity
$result = foreach ($d in $devices) {
    $id = [string]$d.PNPDeviceID
    $name = [string]$d.Name
    $class = [string]$d.PNPClass
    $isUsbRelated = ($id -match 'VID_[0-9A-F]{4}&PID_[0-9A-F]{4}') -or
                    ($id -match '^USB\\(ROOT_HUB|ROOT_HUB30|USB[0-9]?)') -or
                    ($class -eq 'USB')
    if ($isUsbRelated) {
        [PSCustomObject]@{
            Name = $name
            Manufacturer = [string]$d.Manufacturer
            Class = $class
            InstanceId = $id
            Status = [string]$d.Status
            ErrorCode = [int]$d.ConfigManagerErrorCode
            Service = [string]$d.Service
            Present = [bool]$d.Present
        }
    }
}
ConvertTo-Json -InputObject @($result) -Depth 4 -Compress
"""

ERROR_GUIDE = {
    1: ("Device is not configured correctly.", "Open Device Manager, right-click the device, choose Update driver, and follow Windows Update. If that fails, check the device maker's support page."),
    3: ("The driver may be damaged or missing files.", "Restart Windows. Then open Device Manager, update the driver, or uninstall the device and reconnect it so Windows can detect it again."),
    10: ("Windows could not start this device.", "Unplug and reconnect it, try another USB port, restart the computer, then check Device Manager for a driver update."),
    12: ("Windows cannot find enough resources for this device.", "Disconnect other non-essential USB devices, reconnect this device directly to the computer, and restart Windows."),
    14: ("Windows needs to restart this device.", "Restart your computer. If the issue remains, try another port and check Device Manager."),
    18: ("Windows needs to reinstall the driver.", "In Device Manager, right-click the device and choose Uninstall device. Disconnect it, restart Windows, then reconnect it."),
    19: ("The device configuration in the registry is incomplete or damaged.", "In Device Manager, uninstall the affected device and restart Windows. If it returns, install the correct driver from the device manufacturer."),
    22: ("The device is disabled.", "Open Device Manager, right-click the device, and select Enable device."),
    24: ("The device is not present, is not working properly, or does not have all its drivers installed.", "Reconnect the device, try a different port and cable, and check whether it appears in Device Manager."),
    28: ("A driver is not installed.", "In Device Manager, right-click the device and select Update driver. Check Windows Update or the manufacturer's official support page."),
    31: ("Windows cannot load the required driver.", "Restart Windows, then update or reinstall the device driver through Device Manager."),
    32: ("A required driver service is disabled.", "Use Device Manager to update/reinstall the driver. Avoid changing registry or service settings manually."),
    37: ("Windows could not initialize the device driver.", "Restart Windows, then update or reinstall the driver using Device Manager."),
    39: ("Windows cannot load the device driver; it may be missing or damaged.", "Uninstall the device in Device Manager, restart Windows, and reconnect it. Install an official driver if Windows does not."),
    41: ("Windows loaded a driver but could not find the device.", "Disconnect and reconnect the device. Try another port and cable, then restart Windows."),
    43: ("Windows stopped this device because it reported a problem.", "Disconnect the device and restart Windows. Try another USB port and a known-good cable. Test the device on another computer. If it still fails, the device or cable may be faulty."),
    48: ("Windows blocked the driver because it is known to have problems.", "Check Windows Update and the device manufacturer's website for a newer compatible driver."),
    52: ("Windows cannot verify the digital signature of the driver.", "Install a correctly signed driver from Windows Update or the device manufacturer's official website.")
}

def classify_device(device):
    code = int(device.get("error_code") or 0)
    status_text = (device.get("windows_status") or "").lower()

    if code in ERROR_GUIDE:
        issue, advice = ERROR_GUIDE[code]
        # Code 22 is a disabled device; actionable but not necessarily hardware failure.
        level = "WARNING" if code in (22, 24) else "FAIL"
        return level, issue, advice

    if code != 0:
        return "WARNING", f"Windows reports configuration error code {code}.", (
            "Open Device Manager, locate this device, and check its Device status message. "
            "Try another USB port and restart Windows before changing drivers."
        )

    if status_text and status_text not in ("ok", "unknown"):
        return "WARNING", f"Windows reports device status: {device.get('windows_status')}.", (
            "Reconnect the device, try another USB port, and inspect its status in Device Manager."
        )

    return "PASS", "Windows reports no Plug-and-Play configuration error.", (
        "No Windows configuration issue was reported. If the device still does not work, "
        "check its cable, application permissions, and the device manufacturer's software."
    )

def identify_kind(name, device_class, instance_id):
    text = f"{name} {device_class} {instance_id}".lower()
    if "hub" in text or "root_hub" in text:
        return "USB Hub / Controller"
    if "disk" in text or "storage" in text or "mass storage" in text:
        return "Storage"
    if "keyboard" in text:
        return "Keyboard"
    if "mouse" in text or "pointing" in text:
        return "Mouse"
    if "camera" in text or "webcam" in text or "image" in text:
        return "Camera"
    if "bluetooth" in text:
        return "Bluetooth"
    if "audio" in text or "sound" in text:
        return "Audio"
    if "hid" in text:
        return "HID device"
    return device_class or "USB device"

def parse_vid_pid(instance_id):
    vid = re.search(r"VID_([0-9A-Fa-f]{4})", instance_id or "")
    pid = re.search(r"PID_([0-9A-Fa-f]{4})", instance_id or "")
    return (vid.group(1).upper() if vid else "N/A",
            pid.group(1).upper() if pid else "N/A")

def scan_windows():
    if platform.system() != "Windows":
        raise RuntimeError("Live USB scanning is supported on Windows 10/11.")
    command = [
        "powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass",
        "-Command", POWERSHELL_SCRIPT
    ]
    completed = subprocess.run(
        command, capture_output=True, text=True, encoding="utf-8",
        errors="replace", timeout=25, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)
    )
    if completed.returncode != 0:
        message = completed.stderr.strip() or "PowerShell could not read Windows device information."
        raise RuntimeError(message[:900])
    output = completed.stdout.strip()
    if not output:
        raw_devices = []
    else:
        raw_devices = json.loads(output)
        if isinstance(raw_devices, dict):
            raw_devices = [raw_devices]

    devices = []
    for raw in raw_devices:
        instance_id = raw.get("InstanceId") or ""
        # Ignore non-present devices where Windows provides a Present property.
        if raw.get("Present") is False:
            continue
        vid, pid = parse_vid_pid(instance_id)
        item = {
            "name": raw.get("Name") or "Unnamed USB device",
            "manufacturer": raw.get("Manufacturer") or "Not reported by Windows",
            "device_class": raw.get("Class") or "Unknown",
            "kind": identify_kind(raw.get("Name") or "", raw.get("Class") or "", instance_id),
            "vid": vid,
            "pid": pid,
            "instance_id": instance_id,
            "windows_status": raw.get("Status") or "Unknown",
            "error_code": int(raw.get("ErrorCode") or 0),
            "service": raw.get("Service") or "Not reported",
            "source": "Windows Plug-and-Play"
        }
        level, issue, advice = classify_device(item)
        item.update({"result": level, "issue": issue, "advice": advice})
        devices.append(item)

    # Keep the result useful and avoid showing duplicate identical instance IDs.
    unique = {}
    for item in devices:
        unique[item["instance_id"] or item["name"]] = item
    return list(unique.values())

def demo_devices():
    samples = [
        {
            "name": "Demo USB Flash Drive", "manufacturer": "Example Storage Co.",
            "device_class": "DiskDrive", "kind": "Storage", "vid": "1234", "pid": "5678",
            "instance_id": "USB\\VID_1234&PID_5678\\DEMO001", "windows_status": "OK",
            "error_code": 0, "service": "USBSTOR", "source": "Simulated demonstration data",
            "result": "PASS", "issue": "No simulated Windows device error.",
            "advice": "The example device is healthy. In a real scan, compare this with the Windows status of your connected device."
        },
        {
            "name": "Demo USB-C Dock (power warning example)", "manufacturer": "Example Accessories",
            "device_class": "USB", "kind": "USB Hub / Controller", "vid": "2345", "pid": "6789",
            "instance_id": "USB\\VID_2345&PID_6789\\DEMO002", "windows_status": "OK",
            "error_code": 0, "service": "USBHUB3", "source": "Simulated demonstration data",
            "result": "WARNING", "issue": "Demonstration-only power warning: this sample represents a device suspected of drawing too much power.",
            "advice": "This is simulated, not a measurement. Disconnect other bus-powered devices, connect the dock directly to the computer, use its supplied power adapter if required, and check the manufacturer's power requirements."
        },
        {
            "name": "Demo Unknown USB Device (Descriptor Request Failed)", "manufacturer": "Not reported",
            "device_class": "USB", "kind": "Unknown USB device", "vid": "N/A", "pid": "N/A",
            "instance_id": "USB\\UNKNOWN\\DEMO003", "windows_status": "Error",
            "error_code": 43, "service": "Not reported", "source": "Simulated demonstration data",
            "result": "FAIL", "issue": "Windows reports a simulated Code 43 / USB descriptor failure.",
            "advice": "Unplug and reconnect it, try a different USB port and a known-good cable, avoid an unpowered hub, restart Windows, and test the device on another computer. If it fails on multiple computers, the cable or device may be damaged."
        }
    ]
    for d in samples:
        d["simulated"] = True
    return samples

@app.route("/")
def home():
    return render_template("index.html")

@app.route("/api/scan")
def api_scan():
    demo = request.args.get("demo", "false").lower() == "true"
    try:
        devices = demo_devices() if demo else scan_windows()
        for d in devices:
            d.setdefault("simulated", False)
        counts = {
            "total": len(devices),
            "passed": sum(d["result"] == "PASS" for d in devices),
            "warnings": sum(d["result"] == "WARNING" for d in devices),
            "failed": sum(d["result"] == "FAIL" for d in devices)
        }
        return jsonify({
            "success": True, "scanned_at": datetime.now().astimezone().isoformat(timespec="seconds"),
            "mode": "Demo / simulated" if demo else "Live Windows scan",
            "devices": devices, "counts": counts,
            "notice": "Demo results are simulated." if demo else
                      "Windows PnP data only. Electrical voltage/current and physical cable condition are not measured."
        })
    except subprocess.TimeoutExpired:
        return jsonify({"success": False, "error": "Windows device scan timed out. Close other PowerShell tasks and try again."}), 504
    except Exception as exc:
        return jsonify({"success": False, "error": str(exc)}), 500

@app.route("/api/open-device-manager", methods=["POST"])
def open_device_manager():
    try:
        subprocess.Popen(["devmgmt.msc"], shell=True)
        return jsonify({"success": True, "message": "Device Manager was requested. Find the device and open Properties > General to read its status."})
    except Exception as exc:
        return jsonify({"success": False, "error": str(exc)}), 500

@app.route("/api/export")
def export_report():
    demo = request.args.get("demo", "false").lower() == "true"
    try:
        devices = demo_devices() if demo else scan_windows()
        output = io.StringIO()
        fields = ["name", "manufacturer", "kind", "device_class", "vid", "pid",
                  "windows_status", "error_code", "result", "issue", "advice", "instance_id", "source"]
        writer = csv.DictWriter(output, fieldnames=fields, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(devices)
        filename = "usb_diagnostic_report_" + datetime.now().strftime("%Y%m%d_%H%M%S") + ".csv"
        return Response("\ufeff" + output.getvalue(), mimetype="text/csv",
                        headers={"Content-Disposition": f'attachment; filename="{filename}"'})
    except Exception as exc:
        return jsonify({"success": False, "error": str(exc)}), 500

if __name__ == "__main__":
    print("USB Diagnostic Tool starting...")
    print("Open http://127.0.0.1:5000 in your browser.")
    app.run(host="127.0.0.1", port=5000, debug=False)
