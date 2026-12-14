# -*- coding: utf-8 -*-
"""Hardware/network data collection via PowerShell (no Python deps, no admin
needed in the common case). Returns plain dicts ready for the Excel sheets."""
import json
import re
import subprocess
import time

PS_TEMPLATE = r"""
$ErrorActionPreference = 'SilentlyContinue'
$out = [ordered]@{}

$cs  = Get-CimInstance Win32_ComputerSystem
$csSys = Get-CimInstance Win32_SystemEnclosure
$brd = Get-CimInstance Win32_BaseBoard
$bios= Get-CimInstance Win32_BIOS
$cpu = Get-CimInstance Win32_Processor | Select-Object -First 1
$mem = Get-CimInstance Win32_PhysicalMemory
$vgas= Get-CimInstance Win32_VideoController
$cdr = Get-CimInstance Win32_CDROMDrive

$out.computer = [ordered]@{
  manufacturer = $cs.Manufacturer
  model        = $cs.Model
  pcType       = $cs.PCSystemType
  chassis      = $csSys.ChassisTypes
  serial       = $bios.SerialNumber
  part         = $(if ($brd.PartNumber) { $brd.PartNumber } else { $csSys.SMBIOSAssetTag })
  product      = (Get-CimInstance Win32_ComputerSystemProduct).Version
  cpu          = $cpu.Name
  cores        = $cpu.NumberOfCores
  ramModules   = @($mem | ForEach-Object { [ordered]@{ cap = $_.Capacity; type = $_.SMBIOSMemoryType } })
  # mounted ISOs / virtual drives (Microsoft Virtual DVD-ROM, Daemon Tools…) are not a CD drive
  cdrom        = @(Get-CimInstance Win32_CDROMDrive | Where-Object {
                   $_.PNPDeviceID -notmatch 'VEN_MSFT|VIRTUAL|DTSOFT|ELBY|MSFT_VHD' -and
                   $_.Name -notmatch 'Virtual' }).Count
  hostname     = $env:COMPUTERNAME
}

$out.video = @($vgas | ForEach-Object {
  [ordered]@{ name = $_.Name; ram = $_.AdapterRAM }
})

$out.monitors = @(Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorID |
  ForEach-Object {
    [ordered]@{
      brand  = ($_.ManufacturerName  | Where-Object {$_ -ne 0} | ForEach-Object {[char]$_}) -join ''
      model  = ($_.UserFriendlyName  | Where-Object {$_ -ne 0} | ForEach-Object {[char]$_}) -join ''
      serial = ($_.SerialNumberID    | Where-Object {$_ -ne 0} | ForEach-Object {[char]$_}) -join ''
    }
  })

$out.monitorsSize = @(Get-CimInstance -Namespace root\wmi -ClassName WmiMonitorBasicDisplayParams |
  ForEach-Object { [ordered]@{ h = $_.MaxHorizontalImageSize; v = $_.MaxVerticalImageSize } })

$out.printers = @(Get-CimInstance Win32_Printer -Property Name, PortName, PrinterStatus, Default |
  Where-Object { $_.PortName -notmatch '^(nul|FILE|LPT\d|COM\d|PRN|PORTPROMPT|SH(...)?-PC)' } |
  ForEach-Object { [ordered]@{ name = $_.Name; port = $_.PortName; model = $_.DriverName } })

$out.printerPorts = @(Get-CimInstance Win32_TCPIPPrinterPort |
  ForEach-Object { [ordered]@{ name = $_.Name; host = $_.HostAddress; snmp = $_.SNMPEnabled } })

$out.printerPnp = @(Get-PnpDevice -Class Printer -ErrorAction SilentlyContinue |
  ForEach-Object { [ordered]@{ name = $_.FriendlyName; inst = $_.InstanceId; status = $_.Status } })

$out.adapters = @(Get-CimInstance Win32_NetworkAdapterConfiguration -Filter 'IPEnabled = True' |
  ForEach-Object {
    [ordered]@{
      desc = $_.Description
      mac  = $_.MACAddress
      ip4  = @($_.IPAddress | Where-Object { $_ -match '^\d+\.\d+\.\d+\.\d+$' })
      dns  = $_.DNSDomain
    }
  })

$out | ConvertTo-Json -Depth 6 -Compress
"""


def _run_ps(script):
    cp = subprocess.list2cmdline([])  # noop to keep imports tidy
    p = subprocess.run(
        ["powershell", "-NoProfile", "-NonInteractive", "-Command", script],
        capture_output=True, timeout=90)
    txt = p.stdout.decode("utf-8", errors="replace")
    if not txt.strip():
        raise RuntimeError(p.stderr.decode("utf-8", errors="replace") or "empty PS output")
    return json.loads(txt)


def get_wifi_ssid():
    """Parse `netsh wlan show interfaces` for the connected SSID (any locale)."""
    try:
        p = subprocess.run(["netsh", "wlan", "show", "interfaces"],
                           capture_output=True, timeout=15)
        txt = p.stdout.decode("utf-8", errors="replace")
        if p.returncode == 0 and ("SSID" in txt or "SSID" in p.stdout.decode("utf-8", "ignore")):
            for line in txt.splitlines():
                if re.search(r"\bSSID\b", line) and ":" in line and "BSSID" not in line:
                    val = line.split(":", 1)[1].strip()
                    if val:
                        return val
    except Exception:
        pass
    return None


# ---------------- printer SNMP ----------------
def _ber_len_bytes(n):
    if n < 0x80:
        return bytes([n])
    b = b""
    while n:
        b = bytes([n & 0xFF]) + b
        n >>= 8
    return bytes([0x80 | len(b)]) + b


def _ber_tlv(tag, payload):
    return bytes([tag]) + _ber_len_bytes(len(payload)) + payload


def _ber_oid(dotted):
    nums = [int(x) for x in dotted.strip().strip(".").split(".")]
    body = bytes([nums[0] * 40 + nums[1]])
    for n in nums[2:]:
        if n < 0x80:
            body += bytes([n])
        else:
            stack = []
            while n:
                stack.append(n & 0x7F)
                n >>= 7
            for i, v in enumerate(reversed(stack)):
                body += bytes([v | (0x80 if i < len(stack) - 1 else 0)])
    return _ber_tlv(0x06, body)


def _ber_walk(buf, i=0):
    """yield (tag, value_bytes) walking a BER buffer."""
    if i >= len(buf):
        return
    tag = buf[i]
    b0 = buf[i + 1]
    if b0 & 0x80:
        ln = b0 & 0x7F
        n = int.from_bytes(buf[i + 2:i + 2 + ln], "big")
        val = buf[i + 2 + ln:i + 2 + ln + n]
        nxt = i + 2 + ln + n
    else:
        n = b0
        val = buf[i + 2:i + 2 + n]
        nxt = i + 2 + n
    yield tag, val
    yield from _ber_walk(buf, nxt)


def _decode_oid(payload):
    if not payload:
        return ""
    first = payload[0]
    out = [first // 40, first % 40]
    i = 1
    while i < len(payload):
        if payload[i] & 0x80:
            acc = 0
            while i < len(payload) and payload[i] & 0x80:
                acc = (acc << 7) | (payload[i] & 0x7F)
                i += 1
            acc = (acc << 7) | (payload[i] & 0x7F)
            i += 1
            out.append(acc)
        else:
            out.append(payload[i])
            i += 1
    return ".".join(str(n) for n in out)


def _snmp_parse_varbinds(data):
    """yield (oid_string, value_tag, value_bytes) from an SNMP response."""
    for tag, val in _ber_walk(data):
        if tag != 0x30:
            continue  # outer SEQUENCE
        for t2, v2 in _ber_walk(val):
            if t2 not in (0xA0, 0xA2):
                continue  # GET / GET-RESPONSE PDU
            for t3, v3 in _ber_walk(v2):
                if t3 != 0x30:
                    continue  # varbind list
                for t4, v4 in _ber_walk(v3):
                    if t4 != 0x30:
                        continue  # one varbind
                    pr = list(_ber_walk(v4))
                    if len(pr) < 2 or pr[0][0] != 0x06:
                        continue
                    yield _decode_oid(pr[0][1]), pr[1][0], pr[1][1]


def snmp_get(ip, oids, community="public", timeout=1.5, retries=2, port=161):
    """Minimal SNMPv1 GET (raw UDP). Returns {oid_str -> decoded value}."""
    import socket
    sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    sock.settimeout(timeout)
    try:
        vbs = b"".join(
            _ber_tlv(0x30, _ber_oid(o) + _ber_tlv(0x05, b"")) for o in oids)
        pdu = _ber_tlv(0xA0,
                       _ber_tlv(0x02, b"\x07") +
                       _ber_tlv(0x02, b"\x00") +   # error-status
                       _ber_tlv(0x02, b"\x00") +   # error-index
                       _ber_tlv(0x30, vbs))
        packet = _ber_tlv(0x30,
                          _ber_tlv(0x02, b"\x00") +          # SNMPv1 (0)
                          _ber_tlv(0x04, community.encode()) +
                          pdu)
        result = {}
        data = None
        for attempt in range(retries):
            try:
                sock.sendto(packet, (ip, port))
                data, _addr = sock.recvfrom(65535)
                break
            except OSError:
                if attempt == retries - 1:
                    return {}
                time.sleep(0.2)
        if not data:
            return {}
        known = set(oids)
        for oid_s, vt, vv in _snmp_parse_varbinds(data):
            if oid_s not in known:
                continue
            if vt == 0x04:      # OCTET STRING
                if any(b < 0x20 or b > 0x7E for b in vv):
                    # binary content (e.g. an ifPhysAddress MAC)
                    result[oid_s] = ":".join(format(b, "02X") for b in vv)
                else:
                    result[oid_s] = vv.decode("ascii")
            elif vt == 0x02:    # INTEGER
                result[oid_s] = int.from_bytes(vv, "big", signed=True)
            elif vt == 0x06:    # OID (MAC sometimes returned encoded)
                result[oid_s] = ":".join(format(b, "02X") for b in vv)
        return result
    except Exception:
        return {}
    finally:
        try:
            sock.close()
        except Exception:
            pass


SNMP_OIDS = {
    "model": "1.3.6.1.2.1.25.3.2.1.3.1",      # hrDeviceDescr.1
    "serial": "1.3.6.1.2.1.43.5.1.1.17.1",    # prtGeneralSerialNumber.1
    "ifmac": "1.3.6.1.2.1.2.2.1.6.1",         # ifPhysAddress.1
}


def _arp_mac(ip):
    try:
        p = subprocess.run(["arp", "-a", ip], capture_output=True, timeout=10)
        txt = p.stdout.decode("utf-8", errors="replace")
        m = re.search(r"\b([0-9A-Fa-f]{2}[-:]){5}[0-9A-Fa-f]{2}\b", txt)
        if m:
            return m.group(0).replace(":", "-").upper()
    except Exception:
        pass
    return None


def _is_noisy_printer(name):
    lo = (name or "").lower()
    return any(t in lo for t in ("pdf", "onenote", "xps", "fax", "evernote",
                                 "webcast", "redirect", "remote"))


def _lookup_port_ip(port, printer_ports):
    """Windows TCP/IP port -> host dotted IP (port naming varies by driver)."""
    pn = (port or "").upper().replace("(PRTWIND)", "").strip()
    for po in printer_ports or []:
        name, host = po.get("name") or "", po.get("host") or ""
        if host and re.fullmatch(r"\d+\.\d+\.\d+\.\d+", host):
            nameu = name.upper()
            # Windows names TCPIP ports like 'IP_192.168.0.250'; drivers reuse
            # the port name or append it. Try exact then containment.
            if nameu == pn or pn in nameu or nameu in pn:
                return host
    return None


BRAND_MAP = {
    "HP": ("HP", "HEWLETT-PACKARD", "HWP", "HPQ"),
    "Dell": ("DELL", "DELL INC."),
    "Lenovo": ("LENOVO",),
    "Asus": ("ASUSTeK", "ASUS"),
    "Acer": ("ACER",),
    "MSI": ("MSI", "MICRO-STAR"),
    "Samsung": ("SAMSUNG",),
    "Apple": ("APPLE",),
}
MON_BRAND_MAP = {"HPQ": "HP", "HWP": "HP", "DEL": "Dell", "LEN": "Lenovo",
                 "SAM": "Samsung", "BNQ": "BenQ", "AUO": "AUO", "CMN": "Chi Mei",
                 "LGD": "LG", "AUS": "Asus", "SEC": "Samsung", "AOC": "AOC",
                 "PHL": "Philips", "NES": "NEC", "MST": "MSI", "TOS": "Toshiba"}


def _norm_brand(b):
    if not b:
        return None
    b = str(b).strip()
    bl = b.lower()
    for out, aliases in BRAND_MAP.items():
        if any(al.lower() in bl for al in aliases):
            return out
    return b.split()[0].title() if b else None


def _norm_cpu(cpu, ram_gen_from_list=None):
    """'Ci7' + 'Gen N' naming to match the workbook's List sheet conventions."""
    if not cpu:
        return None, None
    s = str(cpu).lower()
    gen = None
    if "xeon" in s:
        conc = "Xenon"  # matches existing data spelling
        # workbook convention: Xeon's Gen column holds the model, e.g. 'E5-2680'
        mx = re.search(r"\b([a-z]\d?)\s*-\s*(\d{4}[a-z]?)\b", s)
        if mx:
            gen = f"{mx.group(1).upper()}-{mx.group(2).upper()}"
        return conc, gen
    if "ryzen" in s:
        mr = re.search(r"ryzen\s*(?:ai\s*)?(\d)", s)
        return (f"Ryzen {mr.group(1)}" if mr else "Ryzen"), None
    mu = re.search(r"core\(?t?m?\)?\s*ultra\s*(\d)", s)
    if mu:
        return f"Ultra {mu.group(1)}", None
    m = re.search(r"\bi\s*([3579])", s)
    conc = f"Ci{m.group(1)}" if m else \
        ("Pentium" if "pentium" in s else
         ("Celeron" if "celeron" in s else
          ("Athlon" if "athlon" in s else "CPU")))

    if conc.startswith("Ci"):
        ms = re.search(r"(\d{1,2})\s*(?:st|nd|rd|th)\s*gen", s)
        if not ms:
            ms = re.search(r"gen(?:eration)?\s*(\d{1,2})", s)
        if ms:
            gen = str(int(ms.group(1)))
        else:
            # Intel model-number heuristic: i7-8850H -> 8 ; i7-1065G7 -> 10 ; i5-12xx -> 12
            m = re.search(r"\bi[3579]\s*-?\s*(\d{3,4})", s.replace(" ", "").replace("\u2011", "-"))
            if m:
                n = m.group(1)
                head2 = int(n[:2])
                head1 = int(n[0])
                if head1 <= 9:
                    gen = str(head1)          # 7xx, 8xx, 9xx era
                else:
                    gen = str(head2)          # 10xx+, 12xx, 13xx ...
    if gen:
        gen = f"Gen {gen}"
    return conc, gen


def _norm_ram(mods):
    """total GB string + 'DDR 3/4/5' matching the List sheet."""
    total = 0
    ddr_types = set()
    for m in mods or []:
        cap = m.get("cap") or 0
        total += int(cap)
        t = int(m.get("type") or 0)
        ddr_types.add(t)
    gb = total / (1024 ** 3)
    ram = f"{int(gb)} GB" if gb else None
    # SMBIOSMemoryType: 20=DDR,21=DDR2,24=DDR3,26=DDR4,34=LPDDR4?,35=? DDR5=34? map careful
    if 26 in ddr_types or 30 in ddr_types:
        gen = "DDR 4"
    elif 24 in ddr_types or 21 in ddr_types or 20 in ddr_types:
        gen = "DDR 3"
    elif 34 in ddr_types or 35 in ddr_types:
        gen = "DDR 5"
    elif 22 in ddr_types:
        gen = "DDR 2"
    else:
        gen = None
    return ram, gen


def _registry_vram():
    """[(driver_desc, true_vram_bytes)] from the display driver registry keys.
    HardwareInformation.qwMemorySize is a 64-bit value = the card's real VRAM."""
    import winreg

    key_path = r"SYSTEM\CurrentControlSet\Control\Class\{4d36e968-e325-11ce-bfc1-08002be10318}"
    out = []
    try:
        root = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, key_path)
    except OSError:
        return out
    with root:
        i = 0
        while True:
            try:
                sub = winreg.EnumKey(root, i)
            except OSError:
                break
            i += 1
            if not re.fullmatch(r"00\d{2}", sub):
                continue
            desc, mem = None, 0
            try:
                with winreg.OpenKey(root, sub) as k:
                    try:
                        v, _ = winreg.QueryValueEx(k, "DriverDesc")
                        desc = v
                    except OSError:
                        desc = None
                    for vn in ("HardwareInformation.qwMemorySize",
                               "HardwareInformation.MemorySize"):
                        try:
                            v, _t = winreg.QueryValueEx(k, vn)
                        except OSError:
                            continue
                        if isinstance(v, bytes):
                            v = int.from_bytes(v[:8], "little") if len(v) >= 8 else 0
                        if isinstance(v, int) and v > 1_000_000:
                            mem = v
                            break
            except OSError:
                continue
            if desc and mem:
                out.append((desc, mem))
    return out


def _registry_vram_for(gpu_name):
    """True VRAM of the registry adapter matching gpu_name (brand-token match)."""
    entries = _registry_vram()
    if not entries:
        return None
    lo = (gpu_name or "").lower()
    vendors = {
        "quadro": ("nvidia", "quadro"), "geforce": ("nvidia", "geforce"),
        "radeon": ("amd", "radeon"), "amd": ("amd", "radeon"),
        "nvidia": ("nvidia", "geforce", "quadro"), "intel": ("intel",),
        "iris": ("intel", "iris"),
    }
    tokens = [v for k, vs in vendors.items() for v in (k,) if k in lo]
    extra = []
    for k, vs in vendors.items():
        if k in lo:
            extra.extend(vs)
    cands = [(d, m) for d, m in entries
             if not tokens or any(t in d.lower() for t in set(tokens + extra))]
    if not cands:
        cands = entries
    return max(m for _d, m in cands)


_VIRTUAL_VGA = ("microsoft basic", "microsoft remote", "remote display", "parsec",
                "citrix", "vmware", "virtualbox", "hyper-v", "displaylink",
                "meta virtual", "spacedesk", "idd ", "indirect display")


def is_builtin_gpu(name):
    """True for graphics built into the CPU (Intel HD/UHD/Iris/Arc iGPU,
    AMD 'Radeon Graphics'/Vega/7x0M APUs) rather than a separate card."""
    lo = (name or "").lower()
    if "intel" in lo or "iris" in lo:
        # Intel Arc A-series / B-series desktop cards are discrete
        return not re.search(r"\barc\b(?:\(tm\))?\s*[ab]\d{3}", lo)
    if any(x in lo for x in ("amd", "radeon", "ati ")):
        return bool(re.search(r"radeon\s*(?:\(tm\))?\s*(?:graphics|vega|r[57] graphics|\d{3}m\b)"
                              r"|vega\s*\d+\s*graphics", lo))
    return False


def _norm_vga(vgas):
    """'4 GB' size (or 'Built-In' for integrated graphics) + 'Nvidia/Intel/AMD'
    brand to match the List sheet."""
    if not vgas:
        return None, None
    # ignore remote-desktop / virtual adapters
    real = [v for v in vgas
            if (v.get("name") or "") and
            not any(x in (v.get("name") or "").lower() for x in _VIRTUAL_VGA)]
    vgas = real or vgas
    # prefer a discrete card if present
    best = None
    for v in vgas:
        name = (v.get("name") or "")
        if not name:
            continue
        if best is None:
            best = v
        elif any(x in name.lower() for x in ("nvidia", "geforce", "quadro", "amd", "radeon")) \
                and not any(x in (best.get("name") or "").lower()
                            for x in ("nvidia", "geforce", "quadro", "amd", "radeon")):
            best = v
    if best is None:
        return None, None
    name = best.get("name") or ""
    lo = name.lower()
    brand = "Nvidia" if any(x in lo for x in ("nvidia", "geforce", "quadro")) else \
        ("AMD" if any(x in lo for x in ("amd", "radeon", "radeon")) else
         ("Intel" if "intel" in lo or "iris" in lo else None))
    if is_builtin_gpu(name):
        # integrated graphics borrow system RAM: the List records them as 'Built-In'
        return "Built-In", brand
    ram = best.get("ram")
    gb = None
    if ram:
        try:
            b = int(ram)
        except (TypeError, ValueError):
            b = 0
        if b and b >= 4294967295:
            # WMI's AdapterRAM is a 32-bit field: any card with >= 4 GB saturates
            # at max-uint32 and the real size must come from the driver registry.
            rb = _registry_vram_for(name)
            b = rb if rb and rb > b else 4294967296  # registry, else assume 4 GB
        if b:
            gb = b / (1024 ** 3)
    # round instead of floor so values like 4008 MB (dxdiag-style) show as 4 GB
    val = f"{int(round(gb))} GB" if gb else None
    if val is None:
        m = re.search(r'\b(\d{1,2})\s?GB\b', name, re.IGNORECASE)
        if m:
            val = f"{m.group(1)} GB"
    return val, brand


def enrich_printers(raw):
    """Attach real printer identity via SNMP: for physically installed queues
    resolve their TCP/IP port -> IP, query the printer (hrDeviceDescr model,
    prtGeneralSerialNumber serial), and read the MAC from the ARP table.
    For USB-port printers take the serial from the PnP instance id.
    Network failures simply leave Windows' own info in place."""
    ports = raw.get("printerPorts") or []
    pnps = raw.get("printerPnp") or []
    for pr in raw.get("printers") or []:
        if _is_noisy_printer(pr.get("name")):
            pr["_skip"] = True
            continue
        port = (pr.get("port") or "").strip()
        host = _lookup_port_ip(port, ports)

        # USB-connected printer: serial lives in the PnP instance id
        pnp_inst = None
        for p in pnps:
            fname = (p.get("name") or "").split(" [")[0].strip()
            if fname and fname == (pr.get("name") or "").strip():
                inst = p.get("inst") or ""
                if inst.startswith("USBPRINT\\"):
                    pnp_inst = inst
                    break
        if pnp_inst and not host:
            segs = [s for s in pnp_inst.split("\\") if s]
            if len(segs) >= 3:
                pr["_serial"] = segs[2].strip()

        if not host:
            continue
        pr["_ip"] = host
        pr["_net_name"] = "LAN"
        snmp = snmp_get(host, list(SNMP_OIDS.values()))
        for oid, val in snmp.items():
            key = None
            for oidp, k in SNMP_OIDS.items():
                if oid.startswith(oidp.rsplit(".", 1)[0]):
                    key = k
                    break
            if key == "serial" and isinstance(val, str) and val.strip():
                pr["_snmp_serial"] = val.strip()
            elif key == "model" and isinstance(val, str) and val.strip():
                pr["_snmp_model"] = val.strip()
            elif key == "ifmac" and val:
                mac = val if isinstance(val, str) else \
                    ":".join(format(b, "02X") for b in val)
                mac = mac.upper().replace(":", "-")
                if re.fullmatch(r"[0-9A-F]{2}(?:-[0-9A-F]{2}){5}", mac):
                    pr["_snmp_mac"] = mac
        pr["_mac"] = pr.get("_snmp_mac") or _arp_mac(host)
    return raw


def collect():
    """Blocking scan. Returns raw dict (use normalize() for Excel-shaped data)."""
    raw = _run_ps(PS_TEMPLATE)
    raw["ssid"] = get_wifi_ssid()

    # laptop vs desktop
    comp = raw.get("computer") or {}
    pc_type = int(comp.get("pcType") or 0)
    chassis = comp.get("chassis") or []
    laptop = pc_type in (2, 3) or any(int(c) in (9, 10, 14) for c in chassis if str(c).lstrip('-').isdigit())
    raw["is_laptop"] = laptop
    enrich_printers(raw)
    return raw


def split_model_part(d):
    """Company convention: when Model ends with a number, that number belongs
    in Part (e.g. Model 'Precision 3530' -> Model 'Precision', Part '3530').
    Only applied when Part is empty; models that are only a number stay intact.
    Operates on a dict of values and returns an updated copy."""
    model = d.get("Model")
    if model is None or d.get("Part"):
        return d
    tokens = str(model).strip().split()
    if len(tokens) > 1 and re.fullmatch(r"\d+(?:\.\d+)?", tokens[-1]):
        d = dict(d)
        d["Model"] = " ".join(tokens[:-1])
        d["Part"] = tokens[-1]
    return d


# standard laptop panel sizes by aspect ratio (16:9 vs 16:10 / 3:2)
_PANELS_WIDE = (11.6, 12.5, 13.3, 14, 15.6, 17.3)
_PANELS_TALL = (12.1, 13.3, 13.5, 14, 15.4, 16, 17)


def laptop_panel_size(h_cm, v_cm):
    """Nominal size of a laptop panel from EDID width/height in cm.
    EDID rounds to whole cm, so a 15.6\" panel measures ~15.3\"; snap to the
    nearest standard size of the same aspect ratio."""
    diag = (h_cm * h_cm + v_cm * v_cm) ** 0.5 / 2.54
    sizes = _PANELS_WIDE if h_cm / v_cm >= 1.7 else _PANELS_TALL
    best = min(sizes, key=lambda s: abs(s - diag))
    return best if abs(best - diag) <= 0.6 else round(diag, 1)


def normalize(raw):
    """Shape a collected scan into Excel-ready values."""
    comp = raw.get("computer") or {}
    laptop = raw.get("is_laptop")

    cpu, cpu_gen = _norm_cpu(comp.get("cpu"))
    ram, ram_gen = _norm_ram(comp.get("ramModules"))
    vga, vga_brand = _norm_vga(raw.get("video"))
    size = None
    sizes = []
    for m in raw.get("monitorsSize") or []:
        try:
            h, v = float(m.get("h") or 0), float(m.get("v") or 0)
            if h and v:
                sizes.append((h, v))
        except (TypeError, ValueError):
            pass
    if laptop and sizes:
        # builtin panel = smallest
        h, v = min(sizes, key=lambda hv: hv[0] * hv[0] + hv[1] * hv[1])
        size = laptop_panel_size(h, v)

    serial = (comp.get("serial") or "").strip() or None
    hostname = comp.get("hostname")

    # network: primary adapter = 192.168.x preferred, else first adapter with a v4 IP
    adapters = raw.get("adapters") or []
    candidates = [a for a in adapters if a.get("ip4")]
    best = None
    for pref in ("192.168.", "10.", "172."):
        for a in candidates:
            if (a.get("ip4") or [""])[0].startswith(pref) and \
                    not (a.get("ip4") or [""])[0].startswith("169.254."):
                best = a
                break
        if best:
            break
    best = best or (candidates[0] if candidates else (adapters[0] if adapters else None))
    net = best
    net_name, net_ip, net_mac = None, None, None
    if net:
        ip4 = net.get("ip4") or []
        net_ip = ip4[0] if ip4 else None
        net_mac = net.get("mac")
        ssid = raw.get("ssid")
        if ssid:
            net_name = f"WiFi: {ssid}"
        else:
            net_name = "LAN"

    computer = split_model_part({
        "Type": "Laptop" if laptop else "Desktop",
        "Brand": _norm_brand(comp.get("manufacturer")),
        "Model": comp.get("model"),
        "Part": comp.get("part") or comp.get("product"),
        "Serial": serial,
        "Size": size,
        "CPU": cpu, "CPU Gen": cpu_gen,
        "Ram": ram, "Ram Gen": ram_gen,
        "Vga": vga, "Vga Brand": vga_brand,
        "CD": "CD" if int(comp.get("cdrom") or 0) > 0 else "None",
        "_hostname": hostname,
        "_net_name": net_name, "_net_ip": net_ip, "_net_mac": net_mac,
        "_adapters": adapters, "_ssid": raw.get("ssid"),
    })

    monitors = []
    for m, s in zip(raw.get("monitors") or [], raw.get("monitorsSize") or []):
        brand_code = (m.get("brand") or "").strip()
        model = (m.get("model") or "").strip()
        if any(ord(ch) < 0x20 for ch in model):
            model = "".join(ch for ch in model if ord(ch) >= 0x20).strip()
        serial = (m.get("serial") or "").strip()
        if serial in ("0", "None", ""):
            serial = None
        mon = {
            "Type": "Monitor",
            "Brand": MON_BRAND_MAP.get(brand_code.upper(), brand_code or None),
            "Model": model or None,
            "Part": None,
            "Serial": serial,
            "Size": None,
        }
        try:
            h, v = float(s.get("h") or 0), float(s.get("v") or 0)
            if h and v:
                mon["Size"] = round(((h * h + v * v) ** 0.5) / 2.54)
        except (TypeError, ValueError):
            pass
        # skip panels already covered by laptop builtin display tag
        monitors.append(split_model_part(mon))

    printers = []
    for p in raw.get("printers") or []:
        if p.get("_skip"):
            continue
        nm = (p.get("name") or "")
        model = (p.get("model") or "").replace(" Model", "")
        snmp_model = p.get("_snmp_model") or model
        # driver names like "HP LaserJet M425dn PCL6" need trimming:
        # keep only the SNMP-provided model when present
        printers.append(split_model_part({
            "Type": "Printer",
            "Brand": _norm_brand(nm.split()[0] if nm else snmp_model),
            "Model": (snmp_model or nm) or None,
            "Part": model,
            "Serial": p.get("_snmp_serial") or p.get("_serial") or None,
            "_raw": nm,
            "_pnet_name": p.get("_net_name"),
            "_pnet_ip": p.get("_ip"),
            "_pnet_mac": p.get("_mac"),
        }))
    return {"computer": computer, "monitors": monitors, "printers": printers}


def quick_check():
    raw = collect()
    return normalize(raw)
