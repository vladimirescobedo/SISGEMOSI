import ipaddress
import os
import re
import socket
import subprocess
import time
import unicodedata
import urllib.error
import urllib.request
from concurrent.futures import ThreadPoolExecutor


MAX_SCAN_ADDRESSES = 256
DEVICE_TYPES = (
    "Laptop",
    "Celular",
    "PC",
    "Tablet",
    "Impresora",
    "Router / AP",
    "Otro",
    "Por revisar",
)

# Prefijos OUI comunes para identificar fabricante y tipo probable en oficina
OUI_PREFIX_MAP = {
    "00:1A:11": ("Google", "Celular"),
    "3C:5A:B4": ("Google", "Celular"),
    "F4:F5:D8": ("Google", "Celular"),
    "00:17:F2": ("Apple", "Laptop"),
    "00:1E:C2": ("Apple", "Laptop"),
    "28:CF:E9": ("Apple", "Laptop"),
    "3C:15:C2": ("Apple", "Laptop"),
    "A4:5E:60": ("Apple", "Laptop"),
    "BC:52:B7": ("Apple", "Celular"),
    "D0:25:98": ("Apple", "Celular"),
    "F0:DB:F8": ("Apple", "Celular"),
    "00:12:FB": ("Samsung", "Celular"),
    "00:15:99": ("Samsung", "Impresora"),
    "18:3A:2D": ("Samsung", "Celular"),
    "28:39:5E": ("Samsung", "Celular"),
    "50:01:BB": ("Samsung", "Celular"),
    "84:25:DB": ("Samsung", "Celular"),
    "BC:14:85": ("Samsung", "Celular"),
    "CC:07:AB": ("Samsung", "Celular"),
    "00:9E:C8": ("Xiaomi", "Celular"),
    "28:6C:07": ("Xiaomi", "Celular"),
    "34:CE:00": ("Xiaomi", "Celular"),
    "64:B4:73": ("Xiaomi", "Celular"),
    "7C:1D:D9": ("Xiaomi", "Celular"),
    "9C:99:A0": ("Xiaomi", "Celular"),
    "00:E0:FC": ("Huawei", "Router / AP"),
    "24:69:A5": ("Huawei", "Celular"),
    "48:46:FB": ("Huawei", "Celular"),
    "70:72:3C": ("Huawei", "Celular"),
    "D4:6A:6A": ("Huawei", "Celular"),
    "14:1A:A3": ("Motorola", "Celular"),
    "40:78:6A": ("Motorola", "Celular"),
    "CC:C3:EA": ("Motorola", "Celular"),
    "00:21:CC": ("Lenovo", "Laptop"),
    "28:D2:44": ("Lenovo", "Laptop"),
    "54:EE:75": ("Lenovo", "Laptop"),
    "8C:16:45": ("Lenovo", "Laptop"),
    "C8:5B:76": ("Lenovo", "Laptop"),
    "00:14:22": ("Dell", "PC"),
    "18:03:73": ("Dell", "PC"),
    "34:17:EB": ("Dell", "Laptop"),
    "54:9F:35": ("Dell", "Laptop"),
    "D4:BE:D9": ("Dell", "Laptop"),
    "00:1B:78": ("HP", "PC"),
    "00:21:5A": ("HP", "Laptop"),
    "10:60:4B": ("HP", "PC"),
    "3C:D9:2B": ("HP", "Impresora"),
    "94:57:A5": ("HP", "Laptop"),
    "EC:B1:D7": ("HP", "Impresora"),
    "00:0C:6E": ("ASUS", "Laptop"),
    "1C:87:2C": ("ASUS", "Router / AP"),
    "2C:FD:A1": ("ASUS", "Laptop"),
    "AC:22:0B": ("ASUS", "Laptop"),
    "00:1D:72": ("Acer", "Laptop"),
    "20:6A:8A": ("Acer", "Laptop"),
    "C0:38:96": ("Acer", "Laptop"),
    "00:1B:21": ("Intel", "PC"),
    "3C:97:0E": ("Wistron / Lenovo", "Laptop"),
    "48:2A:E3": ("Intel", "Laptop"),
    "80:86:F2": ("Intel", "Laptop"),
    "A4:4C:C8": ("Dell", "Laptop"),
    "00:E0:4C": ("Realtek", "PC"),
    "50:C7:BF": ("TP-Link", "Router / AP"),
    "B0:BE:76": ("TP-Link", "Router / AP"),
    "C0:25:E9": ("TP-Link", "Router / AP"),
    "18:E8:29": ("Ubiquiti", "Router / AP"),
    "24:5A:4C": ("Ubiquiti", "Router / AP"),
    "74:83:C2": ("Ubiquiti", "Router / AP"),
    "4C:5E:0C": ("MikroTik", "Router / AP"),
    "64:D1:54": ("MikroTik", "Router / AP"),
    "00:1B:A9": ("Brother", "Impresora"),
    "00:26:AB": ("Epson", "Impresora"),
    "00:1E:8F": ("Canon", "Impresora"),
}


def _ascii_lower(value):
    normalized = unicodedata.normalize("NFKD", str(value or ""))
    return normalized.encode("ascii", "ignore").decode("ascii").lower()


def normalize_mac(mac_address):
    raw = str(mac_address or "").strip().upper().replace("-", ":")
    if re.fullmatch(r"(?:[0-9A-F]{2}:){5}[0-9A-F]{2}", raw):
        return raw
    return ""


def infer_vendor_from_mac(mac_address):
    mac_norm = normalize_mac(mac_address)
    if not mac_norm:
        return "Red Local", None
    prefix = mac_norm[:8]
    if prefix in OUI_PREFIX_MAP:
        return OUI_PREFIX_MAP[prefix]
    # Detección de MAC aleatoria (bit LAA: segundo nibble en 2, 6, A, E), muy común en celulares modernos
    second_nibble = mac_norm[1]
    if second_nibble in ("2", "6", "A", "E"):
        return "MAC Aleatoria (Móvil/Wi-Fi)", "Celular"
    return "Red Local", None


def infer_device_type(hostname, mac_address="", vendor=""):
    hostname_normalized = _ascii_lower(hostname)
    if any(
        token in hostname_normalized
        for token in (
            "iphone", "android", "samsung", "galaxy", "pixel", "redmi",
            "xiaomi", "poco", "huawei", "motorola", "moto-", "oppo", "realme", "phone",
        )
    ):
        return "Celular"
    if any(token in hostname_normalized for token in ("ipad", "tablet", "tab-")):
        return "Tablet"
    if any(
        token in hostname_normalized
        for token in ("laptop", "notebook", "thinkpad", "macbook", "surface", "inspiron", "pavilion", "vivobook")
    ):
        return "Laptop"
    if any(token in hostname_normalized for token in ("printer", "impresora", "epson", "brother", "canon", "ricoh", "kyocera")):
        return "Impresora"
    if any(token in hostname_normalized for token in ("router", "gateway", "mikrotik", "ubiquiti", "unifi", "ap-", "tplink")):
        return "Router / AP"
    if any(token in hostname_normalized for token in ("desktop", "workstation", "pc-", "optiplex", "thinkcentre")):
        return "PC"

    _, inferred_from_mac = infer_vendor_from_mac(mac_address)
    if inferred_from_mac:
        return inferred_from_mac

    vendor_norm = _ascii_lower(vendor)
    if any(token in vendor_norm for token in ("xiaomi", "motorola", "samsung", "aleatoria")):
        return "Celular"
    if any(token in vendor_norm for token in ("lenovo", "acer", "asus", "apple")):
        return "Laptop"
    if any(token in vendor_norm for token in ("brother", "epson", "canon")):
        return "Impresora"
    if any(token in vendor_norm for token in ("tp-link", "ubiquiti", "mikrotik")):
        return "Router / AP"

    return "Por revisar"


def parse_windows_ipconfig(output, local_ip):
    lines = output.splitlines()
    matching_lines = [
        index for index, line in enumerate(lines)
        if re.search(rf"(?<![\d.]){re.escape(local_ip)}(?![\d.])", line)
    ]
    if not matching_lines:
        raise RuntimeError("No se encontró la IP local en la salida de ipconfig.")

    for index in matching_lines:
        start = max(0, index - 12)
        end = min(len(lines), index + 13)
        subnet_mask = None
        gateway = "No detectada"
        for line in lines[start:end]:
            normalized = _ascii_lower(line)
            ip_match = re.search(r"\b(?:\d{1,3}\.){3}\d{1,3}\b", line)
            if not ip_match:
                continue
            if "mascara" in normalized or "mask" in normalized:
                subnet_mask = ip_match.group(0)
            elif "enlace" in normalized or "gateway" in normalized:
                gateway = ip_match.group(0)
        if subnet_mask:
            return subnet_mask, gateway

    raise RuntimeError("No se pudo determinar la máscara de subred del adaptador activo.")


def detect_local_network():
    if os.name != "nt":
        raise RuntimeError(
            "La detección de red requiere ejecutar SISGEMOSI en un equipo Windows conectado a la LAN de la oficina."
        )

    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as probe:
            probe.connect(("8.8.8.8", 80))
            local_ip = probe.getsockname()[0]
    except OSError:
        try:
            local_ip = socket.gethostbyname(socket.gethostname())
        except OSError as error:
            raise RuntimeError("No se pudo determinar la IP del adaptador de red activo.") from error

    try:
        result = subprocess.run(
            ["ipconfig"],
            check=True,
            capture_output=True,
            text=True,
            encoding="cp850",
            errors="replace",
            timeout=10,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except (OSError, subprocess.SubprocessError) as error:
        raise RuntimeError("No se pudo leer la configuración de red de Windows.") from error

    subnet_mask, gateway = parse_windows_ipconfig(result.stdout, local_ip)
    try:
        detected_network = ipaddress.IPv4Network(f"{local_ip}/{subnet_mask}", strict=False)
    except ipaddress.AddressValueError as error:
        raise RuntimeError("Windows devolvió una máscara de red inválida.") from error

    configured_cidr = os.environ.get("SISGEMOSI_NETWORK_CIDR", "").strip()
    network = detected_network
    if configured_cidr:
        try:
            configured_network = ipaddress.IPv4Network(configured_cidr, strict=False)
        except ipaddress.AddressValueError as error:
            raise RuntimeError("SISGEMOSI_NETWORK_CIDR no contiene una red IPv4 válida.") from error
        if ipaddress.IPv4Address(local_ip) not in configured_network or not configured_network.subnet_of(detected_network):
            raise RuntimeError(
                "SISGEMOSI_NETWORK_CIDR debe ser una subred de la red detectada y contener la IP de este servidor."
            )
        network = configured_network

    return {
        "local_ip": local_ip,
        "subnet_mask": subnet_mask,
        "cidr": str(network),
        "gateway": gateway,
        "metodo": "Nativo Windows (ARP + Ping)",
        "arp_deep_scan": False,
    }


def _ping_rapido(ip_str):
    try:
        res = subprocess.run(
            ["ping", "-n", "1", "-w", "250", ip_str],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=2,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        return ip_str if res.returncode == 0 else None
    except (OSError, subprocess.SubprocessError):
        return None


def _medir_salud_host(ip_str, tiene_mac=False):
    try:
        proc = subprocess.run(
            ["ping", "-n", "4", "-w", "400", ip_str],
            capture_output=True,
            text=True,
            encoding="cp850",
            errors="ignore",
            timeout=4,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        out = proc.stdout

        loss_match = re.search(r"(\d+)%", out)
        loss = int(loss_match.group(1)) if loss_match else (0 if proc.returncode == 0 else 100)

        tiempos = [
            float(t)
            for t in re.findall(r"(?:tiempo|time)[=<]\s*(\d+(?:\.\d+)?)\s*ms", out, re.IGNORECASE)
        ]
        if not tiempos and re.search(r"(?:tiempo|time)<1", out, re.IGNORECASE):
            tiempos = [0.5]

        avg_ms = round(sum(tiempos) / len(tiempos), 1) if tiempos else None

        if loss == 100 and tiene_mac:
            health = "firewall"
        elif 0 < loss < 100 or (avg_ms is not None and avg_ms >= 100):
            health = "critical"
        elif avg_ms is not None and avg_ms >= 40:
            health = "warning"
        elif loss == 100:
            health = "critical"
        else:
            health = "ok"

        return avg_ms, loss, health
    except (OSError, subprocess.SubprocessError):
        return None, 100, "firewall" if tiene_mac else "critical"


def _detectar_duplicados_scapy(cidr):
    try:
        from scapy.all import ARP, Ether, srp  # type: ignore

        pkt = Ether(dst="ff:ff:ff:ff:ff:ff") / ARP(pdst=cidr)
        ans, _ = srp(pkt, timeout=2, multi=True, verbose=False)
        ip_macs = {}
        for _, rcv in ans:
            ip = rcv.psrc
            mac = rcv.hwsrc.upper()
            ip_macs.setdefault(ip, set()).add(mac)
        return True, {ip: sorted(list(macs)) for ip, macs in ip_macs.items()}
    except Exception:
        return False, {}


def _read_arp_table(network):
    try:
        result = subprocess.run(
            ["arp", "-a"],
            check=True,
            capture_output=True,
            text=True,
            encoding="cp850",
            errors="ignore",
            timeout=10,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except (OSError, subprocess.SubprocessError) as error:
        raise RuntimeError("No se pudo leer la tabla ARP de Windows.") from error

    entries = {}
    pattern = re.compile(
        r"(\d{1,3}(?:\.\d{1,3}){3})\s+"
        r"([0-9a-fA-F]{2}(?:[-:][0-9a-fA-F]{2}){5})\s+\S+"
    )
    for line in result.stdout.splitlines():
        match = pattern.search(line)
        if not match:
            continue
        ip_address, mac_address = match.groups()
        mac_clean = mac_address.upper().replace("-", ":")
        if mac_clean == "FF:FF:FF:FF:FF:FF":
            continue
        try:
            parsed_ip = ipaddress.IPv4Address(ip_address)
        except ipaddress.AddressValueError:
            continue
        if parsed_ip not in network or parsed_ip.is_multicast or parsed_ip == network.broadcast_address:
            continue
        entries[ip_address] = mac_clean
    return entries


def _resolve_hostname(ip_address, local_ip):
    if ip_address == local_ip:
        return f"{socket.gethostname()} (Este equipo)"
    try:
        return socket.gethostbyaddr(ip_address)[0]
    except (OSError, socket.herror):
        return "Sin nombre"


def scan_local_network(network_info):
    try:
        network = ipaddress.IPv4Network(network_info["cidr"], strict=False)
    except (KeyError, ipaddress.AddressValueError) as error:
        raise ValueError("La subred detectada no es válida.") from error

    hosts = [str(address) for address in network.hosts()]
    if len(hosts) > MAX_SCAN_ADDRESSES:
        base = ".".join(network_info["local_ip"].split(".")[:3])
        hosts = [f"{base}.{i}" for i in range(1, 255)]

    activos_ping = set()
    with ThreadPoolExecutor(max_workers=min(80, max(1, len(hosts)))) as executor:
        for res in executor.map(_ping_rapido, hosts):
            if res:
                activos_ping.add(res)

    scapy_ok, scapy_map = _detectar_duplicados_scapy(network_info["cidr"])
    arp_map = _read_arp_table(network)

    duplicates = []
    if scapy_ok:
        network_info["arp_deep_scan"] = True
        network_info["metodo"] = "ARP Profundo (Scapy) + Ping"
        for ip_addr, macs in scapy_map.items():
            if len(macs) > 1:
                duplicates.append({"ip": ip_addr, "macs": macs})
            if macs:
                arp_map[ip_addr] = macs[0]
    else:
        network_info["arp_deep_scan"] = False
        network_info["metodo"] = "Nativo Windows (ARP + Ping)"

    todas_las_ips = sorted(
        activos_ping | set(arp_map.keys()) | {network_info["local_ip"]},
        key=ipaddress.IPv4Address,
    )

    with ThreadPoolExecutor(max_workers=min(30, max(1, len(todas_las_ips)))) as executor:
        nombres_future = executor.submit(
            lambda: list(executor.map(lambda ip: _resolve_hostname(ip, network_info["local_ip"]), todas_las_ips))
        )
        salud_list = list(
            executor.map(lambda ip: _medir_salud_host(ip, ip in arp_map), todas_las_ips)
        )
        nombres_list = nombres_future.result()

    devices = []
    for ip_str, hostname, (lat_ms, loss, health) in zip(todas_las_ips, nombres_list, salud_list):
        mac_raw = arp_map.get(ip_str, "")
        mac_display = mac_raw if mac_raw else ("Local / Sin MAC" if ip_str == network_info["local_ip"] else "Desconocida")
        vendor, _ = infer_vendor_from_mac(mac_raw)
        if ip_str == network_info["local_ip"] and vendor == "Red Local":
            vendor = "Equipo Servidor"
        device_type = "PC" if ip_str == network_info["local_ip"] and infer_device_type(hostname, mac_raw, vendor) == "Por revisar" else infer_device_type(hostname, mac_raw, vendor)

        devices.append({
            "ip": ip_str,
            "mac": mac_display,
            "mac_normalized": mac_raw,
            "vendor": vendor,
            "hostname": hostname,
            "device_type": device_type,
            "status": "up",
            "latency_ms": lat_ms,
            "packet_loss": loss,
            "health": health,
        })

    return {
        "network": network_info,
        "total_devices": len(devices),
        "duplicates": duplicates,
        "devices": devices,
    }


def run_speed_test(gateway):
    local_target = gateway if gateway and gateway != "No detectada" else "10.5.3.2"
    with ThreadPoolExecutor(max_workers=2) as ex:
        f_inet = ex.submit(_medir_salud_host, "8.8.8.8", False)
        f_local = ex.submit(_medir_salud_host, local_target, False)
        ping_inet, _, _ = f_inet.result()
        ping_local, _, _ = f_local.result()

    try:
        import speedtest  # type: ignore

        st = speedtest.Speedtest()
        st.get_best_server()
        dl = round(st.download() / 1_000_000, 2)
        ul = round(st.upload() / 1_000_000, 2)
        return {
            "download_mbps": dl,
            "upload_mbps": ul,
            "ping_internet_ms": ping_inet,
            "ping_local_ms": ping_local,
            "provider": "Speedtest.net",
        }
    except Exception:
        pass

    t0 = time.perf_counter()
    req_dl = urllib.request.Request(
        "https://speed.cloudflare.com/__down?bytes=10000000",
        headers={"User-Agent": "SISGEMOSI/1.0"},
    )
    try:
        with urllib.request.urlopen(req_dl, timeout=20) as resp:
            data_dl = resp.read()
    except (OSError, urllib.error.URLError) as error:
        raise RuntimeError("No se pudo completar la medición de descarga.") from error
    t1 = time.perf_counter()
    elapsed_dl = max(t1 - t0, 0.001)
    dl_mbps = round((len(data_dl) * 8) / (elapsed_dl * 1_000_000), 2)

    payload = b"0" * 2_000_000
    t2 = time.perf_counter()
    req_ul = urllib.request.Request(
        "https://speed.cloudflare.com/__up",
        data=payload,
        method="POST",
        headers={"User-Agent": "SISGEMOSI/1.0", "Content-Type": "application/octet-stream"},
    )
    try:
        with urllib.request.urlopen(req_ul, timeout=20) as resp:
            resp.read()
    except (OSError, urllib.error.URLError) as error:
        raise RuntimeError("No se pudo completar la medición de subida.") from error
    t3 = time.perf_counter()
    elapsed_ul = max(t3 - t2, 0.001)
    ul_mbps = round((len(payload) * 8) / (elapsed_ul * 1_000_000), 2)

    return {
        "download_mbps": dl_mbps,
        "upload_mbps": ul_mbps,
        "ping_internet_ms": ping_inet,
        "ping_local_ms": ping_local,
        "provider": "Cloudflare (Nativo)",
    }
