import wmi
import subprocess
import socket
import getpass
import json
import csv
import os
from datetime import datetime

c = wmi.WMI()

# ======================
# BASIC SYSTEM INFO
# ======================
hostname = socket.gethostname()
username = getpass.getuser()

try:
    ip_address = socket.gethostbyname(hostname)
except:
    ip_address = "N/A"

timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

# ======================
# WINDOWS LICENSE
# ======================
def get_windows_key_last5():
    try:
        output = subprocess.check_output(
            "slmgr /dli",
            shell=True,
            stderr=subprocess.DEVNULL
        ).decode(errors="ignore")
        for line in output.splitlines():
            if "Last 5 characters of installed product key" in line:
                return line.split(":")[-1].strip()
    except:
        pass
    return "N/A"

def get_windows_oem_key():
    try:
        output = subprocess.check_output(
            "wmic path softwarelicensingservice get OA3xOriginalProductKey",
            shell=True,
            stderr=subprocess.DEVNULL
        ).decode().splitlines()
        return output[-1].strip() if output[-1].strip() else "N/A"
    except:
        return "N/A"

# ======================
# OFFICE LICENSE
# ======================
def get_office_license():
    paths = [
        r"C:\Program Files\Microsoft Office\Office16\OSPP.VBS",
        r"C:\Program Files (x86)\Microsoft Office\Office16\OSPP.VBS"
    ]

    for path in paths:
        if os.path.exists(path):
            try:
                output = subprocess.check_output(
                    f'cscript //nologo "{path}" /dstatus',
                    shell=True,
                    stderr=subprocess.DEVNULL
                ).decode(errors="ignore")

                for line in output.splitlines():
                    if "Last 5 characters of installed product key" in line:
                        return "Office 16.x", line.split(":")[-1].strip()
            except:
                pass

    return "Not Installed", "N/A"

# ======================
# COLLECT DATA
# ======================
data = {
    "timestamp": timestamp,
    "hostname": hostname,
    "ip_address": ip_address,
    "username": username,
    "ram": [],
    "cpu": [],
    "storage": [],
    "motherboard": {},
    "system": {},
    "license": {}
}

# RAM
total_ram = 0
for ram in c.Win32_PhysicalMemory():
    capacity_gb = int(ram.Capacity) / (1024**3)
    total_ram += capacity_gb
    data["ram"].append({
        "slot": ram.DeviceLocator,
        "bank": ram.BankLabel,
        "manufacturer": ram.Manufacturer,
        "capacity_gb": round(capacity_gb, 2),
        "speed_mhz": ram.Speed,
        "part_number": ram.PartNumber
    })

# CPU
for cpu in c.Win32_Processor():
    data["cpu"].append({
        "name": cpu.Name,
        "cores": cpu.NumberOfCores,
        "logical_processors": cpu.NumberOfLogicalProcessors
    })

# STORAGE
for disk in c.Win32_DiskDrive():
    data["storage"].append({
        "model": disk.Model,
        "type": disk.MediaType,
        "size_gb": round(int(disk.Size) / (1024**3), 2),
        "status": disk.Status
    })

# MOTHERBOARD
for board in c.Win32_BaseBoard():
    data["motherboard"] = {
        "manufacturer": board.Manufacturer,
        "product": board.Product,
        "serial": board.SerialNumber,
        "version": board.Version
    }

# SYSTEM
for cs in c.Win32_ComputerSystem():
    data["system"] = {
        "manufacturer": cs.Manufacturer,
        "model": cs.Model,
        "total_ram_gb": round(int(cs.TotalPhysicalMemory) / (1024**3), 2)
    }

# LICENSE
office_version, office_key = get_office_license()
data["license"] = {
    "windows_last5": get_windows_key_last5(),
    "windows_oem": get_windows_oem_key(),
    "office_version": office_version,
    "office_last5": office_key
}

# ======================
# EXPORT FILES
# ======================
base_name = f"{hostname}_{datetime.now().strftime('%Y%m%d_%H%M%S')}"

# JSON
with open(f"{base_name}.json", "w", encoding="utf-8") as jf:
    json.dump(data, jf, indent=4)

# ======================
# CSV EXPORT (FULL FROM JSON)
# ======================

cpu = data["cpu"][0] if data["cpu"] else {}

ram_slots = " | ".join(r["slot"] for r in data["ram"])
ram_banks = " | ".join(r["bank"] for r in data["ram"])
ram_manufacturers = " | ".join(r["manufacturer"] for r in data["ram"])
ram_capacities = " | ".join(str(r["capacity_gb"]) for r in data["ram"])
ram_speeds = " | ".join(str(r["speed_mhz"]) for r in data["ram"])
ram_parts = " | ".join(r["part_number"] for r in data["ram"])

disk_models = " | ".join(d["model"] for d in data["storage"])
disk_types = " | ".join(str(d["type"]) for d in data["storage"])
disk_sizes = " | ".join(str(d["size_gb"]) for d in data["storage"])

with open(f"{base_name}.csv", "w", newline="", encoding="utf-8") as cf:
    writer = csv.writer(cf)

    # HEADER
    writer.writerow([
        "Timestamp",
        "Hostname",
        "IP_Address",
        "Username",

        "CPU_Name",
        "CPU_Cores",
        "CPU_Threads",

        "RAM_Total_GB",
        "RAM_Slots_Used",

        "RAM_Slots",
        "RAM_Banks",
        "RAM_Manufacturers",
        "RAM_Capacities_GB",
        "RAM_Speeds_MHz",
        "RAM_PartNumbers",

        "Disk_Models",
        "Disk_Types",
        "Disk_Sizes_GB",

        "MB_Manufacturer",
        "MB_Product",
        "MB_Serial",
        "MB_Version",

        "System_Manufacturer",
        "System_Model",

        "Windows_Last5",
        "Windows_OEM",

        "Office_Version",
        "Office_Last5"
    ])

    # DATA ROW
    writer.writerow([
        data["timestamp"],
        hostname,
        ip_address,
        username,

        cpu.get("name", "N/A"),
        cpu.get("cores", "N/A"),
        cpu.get("logical_processors", "N/A"),

        round(total_ram, 2),
        len(data["ram"]),

        ram_slots,
        ram_banks,
        ram_manufacturers,
        ram_capacities,
        ram_speeds,
        ram_parts,

        disk_models,
        disk_types,
        disk_sizes,

        data["motherboard"].get("manufacturer", "N/A"),
        data["motherboard"].get("product", "N/A"),
        data["motherboard"].get("serial", "N/A"),
        data["motherboard"].get("version", "N/A"),

        data["system"].get("manufacturer", "N/A"),
        data["system"].get("model", "N/A"),

        data["license"]["windows_last5"],
        data["license"]["windows_oem"],

        data["license"]["office_version"],
        data["license"]["office_last5"]
    ])


