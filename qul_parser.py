#!/usr/bin/env python3
"""
qul_parser.py — Parser de archivos .qul (RealTrack Systems / WIMU / SPRO)
===========================================================================
Extrae datos de frecuencia cardíaca (HR) e intervalos R-R del sensor HRM
contenido en archivos .qul de sesiones registradas con dispositivos WIMU.

Uso:
    python qul_parser.py archivo.qul                    # Solo inspeccionar
    python qul_parser.py archivo.qul --export csv       # Exportar a CSV
    python qul_parser.py archivo.qul --export both      # CSV + resumen

Estructura del formato .qul descubierta:
  - Cabecera XML (hasta </TIMEU>) con metadatos del dispositivo, sensores y canales
  - Datos binarios: registros con marcador E1 ED, 2 bytes longitud LE, payload, 1 byte checksum
  - Sensor HRM (CODE=62/0x3E en este dispositivo): 3 canales
      * HeartRate (bpm) — CODE 28
      * R-R interval (ms) — CODE 29
      * BeatCount — CODE 30
"""

from __future__ import annotations

import argparse
import csv
import math
import struct
import sys
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional


# ═══════════════════════════════════════════════════
# Estructuras de datos
# ═══════════════════════════════════════════════════

@dataclass
class SensorChannel:
    name: str
    code: int
    unit: str = ""
    scale: float = 1.0
    offset: float = 0.0
    max_raw: int = 0


@dataclass
class Sensor:
    name: str
    code: int
    sensor_type: int = 0
    magnitude: str = ""
    enabled: bool = True
    channels: list[SensorChannel] = field(default_factory=list)
    device_id: int = 0
    device_type: int = 0


@dataclass
class DeviceInfo:
    name: str = ""
    ip: str = ""
    mac: str = ""
    firmware_ver: str = ""
    device_id: int = 0
    player_name: str = ""
    player_number: int = 0
    timezone: str = ""
    time_offset: str = ""
    time_unix: float = 0.0


@dataclass
class BinaryRecord:
    offset: int            # Posición en el archivo
    length: int            # Longitud del payload
    payload_type: int      # Primer byte del payload
    channel_code: int      # Código de canal (si aplica)
    timestamp: int         # Timestamp en ms (relativo al inicio del dispositivo)
    values: list[float] = field(default_factory=list)


@dataclass
class HRMSample:
    timestamp_ms: int      # Timestamp relativo al dispositivo (ms)
    heart_rate: float      # HR en bpm
    rr_interval: float     # Intervalo R-R en ms (NaN si no hay nuevo latido)
    beat_count: int        # Contador acumulativo de latidos


# ═══════════════════════════════════════════════════
# Parser de cabecera XML
# ═══════════════════════════════════════════════════

def _text(el: Optional[ET.Element], default: str = "") -> str:
    if el is None:
        return default
    return el.text or default


def _float_es(text: str) -> float:
    """Convierte texto con coma decimal (formato español) a float."""
    return float(text.replace(",", "."))


def parse_xml_header(data: bytes) -> tuple[DeviceInfo, list[Sensor], int]:
    """
    Parsea la cabecera XML del archivo .qul.
    Devuelve: (info del dispositivo, lista de sensores, offset donde empiezan los datos binarios).
    """
    # Buscar el fin de la última etiqueta XML antes de los datos binarios
    # El XML termina con </TIMEU> seguido directamente de bytes binarios (E1 ED...)
    timeu_end = data.find(b"</TIMEU>")
    if timeu_end == -1:
        # Fallback: buscar </NODE>
        node_end = data.find(b"</NODE>")
        if node_end == -1:
            raise ValueError("No se encuentra el final de la cabecera XML (</TIMEU> o </NODE>)")
        binary_start = node_end + len(b"</NODE>")
        # Saltar whitespace hasta E1 ED
        while binary_start < len(data) and data[binary_start:binary_start+2] != b"\xE1\xED":
            binary_start += 1
        xml_bytes = data[:node_end + len(b"</NODE>")]
    else:
        binary_start = timeu_end + len(b"</TIMEU>")
        # El XML real termina en </NODE>, lo de TIMEZ/TIMEO/TIMEU está fuera de <NODE>
        # Vamos a parsear hasta </NODE> y leer TIMEZ/TIMEO/TIMEU aparte
        node_end = data.find(b"</NODE>")
        xml_bytes = data[:node_end + len(b"</NODE>")]

    # Parsear XML
    xml_text = xml_bytes.decode("utf-8", errors="replace")
    root = ET.fromstring(xml_text)

    # Device info
    info = DeviceInfo()
    info_el = root.find("INFO")
    if info_el is not None:
        info.name = _text(info_el.find("NAME"))
        info.ip = _text(info_el.find("IP"))
        info.mac = _text(info_el.find("MAC"))
        info.firmware_ver = _text(info_el.find("VER"))
        info.device_id = int(_text(info_el.find("ID"), "0"))

    player_el = root.find("PLAYER")
    if player_el is not None:
        info.player_name = _text(player_el.find("PLAYER_NAME"))
        info.player_number = int(_text(player_el.find("PLAYER_NUMBER"), "0"))

    # Timezone info (fuera de <NODE>)
    extra_text = data[node_end + len(b"</NODE>"):binary_start].decode("utf-8", errors="replace")
    for tag, attr in [("TIMEZ", "timezone"), ("TIMEO", "time_offset")]:
        s = f"<{tag}>"
        e = f"</{tag}>"
        idx_s = extra_text.find(s)
        idx_e = extra_text.find(e)
        if idx_s >= 0 and idx_e >= 0:
            setattr(info, attr, extra_text[idx_s + len(s):idx_e])
    s_tu = extra_text.find("<TIMEU>")
    e_tu = extra_text.find("</TIMEU>")
    if s_tu >= 0 and e_tu >= 0:
        try:
            info.time_unix = float(extra_text[s_tu + len("<TIMEU>"):e_tu])
        except ValueError:
            pass

    # Sensors
    sensors = []
    sensors_el = root.find("SENSORS")
    if sensors_el is not None:
        for sensor_el in sensors_el.findall("SENSOR"):
            s = Sensor(
                name=_text(sensor_el.find("NAME")),
                code=int(_text(sensor_el.find("CODE"), "0")),
                sensor_type=int(_text(sensor_el.find("TYPE"), "0")),
                magnitude=_text(sensor_el.find("MAGNITUDE")),
                enabled=_text(sensor_el.find("ENABLED")) == "1",
            )
            # Device params (HRM)
            params_el = sensor_el.find("PARAMS")
            if params_el is not None:
                did = params_el.find("DEVICE_ID")
                if did is not None:
                    s.device_id = int(did.text or "0")
            dt = sensor_el.find("DEVICE_TYPE")
            if dt is not None:
                s.device_type = int(dt.text or "0")

            # Channels
            channels_el = sensor_el.find("CHANNELS")
            if channels_el is not None:
                for ch_el in channels_el.findall("CHANNEL"):
                    ch = SensorChannel(
                        name=_text(ch_el.find("NAME")),
                        code=int(_text(ch_el.find("CODE"), "0")),
                        unit=_text(ch_el.find("UNIT")),
                    )
                    scale_t = _text(ch_el.find("SCALE"))
                    if scale_t:
                        try:
                            ch.scale = _float_es(scale_t)
                        except ValueError:
                            pass
                    offset_t = _text(ch_el.find("OFFSET"))
                    if offset_t:
                        try:
                            ch.offset = _float_es(offset_t)
                        except ValueError:
                            pass
                    mr = _text(ch_el.find("MAXRAW"))
                    if mr:
                        try:
                            ch.max_raw = int(mr)
                        except ValueError:
                            pass
                    s.channels.append(ch)
            sensors.append(s)

    return info, sensors, binary_start


# ═══════════════════════════════════════════════════
# Parser de datos binarios
# ═══════════════════════════════════════════════════

def find_hrm_channel_code(sensors: list[Sensor]) -> int:
    """Busca el CODE del sensor HRM en la cabecera XML."""
    for s in sensors:
        if s.name == "HRM" or "heart" in s.magnitude.lower():
            return s.code
    return -1


def find_summary_channel_code(sensors: list[Sensor]) -> int:
    """Busca un canal de resumen que podría contener HR a baja frecuencia."""
    # El canal 0x2A (42) parece ser un resumen con HR, RR, etc.
    # Puede variar por dispositivo; retornamos 0x2A como default
    return 0x2A


def parse_binary_records(data: bytes, binary_start: int,
                         target_channel_codes: set[int] | None = None
                         ) -> list[BinaryRecord]:
    """
    Parsea todos los registros binarios del archivo.
    Si target_channel_codes se especifica, solo almacena esos canales.
    
    Formato de registro:
      E1 ED [len_lo] [len_hi] [payload: len bytes] [checksum: 1 byte]
    
    Payload tipo 06 (canal de sensor):
      06 [channel_code] 00 [timestamp_ms: uint32 LE] [values: float32...]
    
    Payload tipo 02 (posición/otro):
      02 00 01 [timestamp_ms: uint32 LE] [double64 value]
    """
    records = []
    pos = binary_start

    while pos < len(data) - 4:
        # Buscar marcador E1 ED
        if data[pos] != 0xE1 or data[pos + 1] != 0xED:
            pos += 1
            continue

        length = struct.unpack_from("<H", data, pos + 2)[0]
        payload_start = pos + 4

        if payload_start + length > len(data):
            break  # Registro truncado al final

        payload = data[payload_start:payload_start + length]

        if length >= 7 and payload[0] == 0x06:
            chan_code = payload[1]

            if target_channel_codes is not None and chan_code not in target_channel_codes:
                pos = payload_start + length + 1
                continue

            timestamp = struct.unpack_from("<I", payload, 3)[0]
            # Parsear valores float32 restantes
            values = []
            val_offset = 7
            while val_offset + 4 <= length:
                val = struct.unpack_from("<f", payload, val_offset)[0]
                values.append(val)
                val_offset += 4

            records.append(BinaryRecord(
                offset=pos,
                length=length,
                payload_type=0x06,
                channel_code=chan_code,
                timestamp=timestamp,
                values=values,
            ))

        pos = payload_start + length + 1  # +1 para el byte de checksum

    return records


def extract_hrm_samples(records: list[BinaryRecord],
                        hrm_code: int) -> list[HRMSample]:
    """
    Extrae muestras HRM del canal del sensor HRM.
    Canal HRM (CODE=0x3E/62): len=19, 3 float32 → HR, RR, BeatCount
    """
    samples = []
    for rec in records:
        if rec.channel_code == hrm_code and len(rec.values) >= 3:
            hr = rec.values[0]
            rr = rec.values[1]
            bc = int(rec.values[2])
            samples.append(HRMSample(
                timestamp_ms=rec.timestamp,
                heart_rate=hr,
                rr_interval=rr,
                beat_count=bc,
            ))
    return samples


def extract_summary_hr(records: list[BinaryRecord],
                       summary_code: int) -> list[tuple[int, float]]:
    """
    Extrae HR del canal de resumen (0x2A/42).
    Canal 0x2A: len=23, 4 float32 → v1=HR, v2=?, v3=?, v4=?
    """
    hr_data = []
    for rec in records:
        if rec.channel_code == summary_code and len(rec.values) >= 1:
            hr_data.append((rec.timestamp, rec.values[0]))
    return hr_data


# ═══════════════════════════════════════════════════
# Exportación
# ═══════════════════════════════════════════════════

def export_hrm_csv(samples: list[HRMSample], output_path: Path,
                   info: DeviceInfo) -> None:
    """Exporta las muestras HRM a un archivo CSV."""
    with open(output_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow([
            "timestamp_ms", "heart_rate_bpm", "rr_interval_ms",
            "beat_count", "rr_valid"
        ])
        for s in samples:
            rr_valid = not math.isnan(s.rr_interval)
            writer.writerow([
                s.timestamp_ms,
                round(s.heart_rate, 1),
                round(s.rr_interval, 2) if rr_valid else "",
                s.beat_count,
                1 if rr_valid else 0,
            ])
    print(f"  ✔ CSV exportado: {output_path}  ({len(samples)} filas)")


def export_rr_intervals_csv(samples: list[HRMSample], output_path: Path) -> None:
    """
    Exporta SOLO los intervalos R-R válidos a un CSV simple.
    Este formato es compatible con la mayoría de software HRV (Kubios, etc.)
    """
    valid_rr = [s for s in samples if not math.isnan(s.rr_interval)]
    with open(output_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["RR_ms"])
        for s in valid_rr:
            writer.writerow([round(s.rr_interval, 2)])
    print(f"  ✔ RR intervals exportados: {output_path}  ({len(valid_rr)} intervalos válidos)")


# ═══════════════════════════════════════════════════
# Informe de inspección
# ═══════════════════════════════════════════════════

def print_inspection_report(info: DeviceInfo, sensors: list[Sensor],
                            samples: list[HRMSample],
                            summary_hr: list[tuple[int, float]],
                            binary_start: int, file_size: int) -> None:
    """Imprime un informe detallado de la inspección del archivo."""
    print("=" * 72)
    print("  INFORME DE INSPECCIÓN .qul")
    print("=" * 72)

    # Dispositivo
    print(f"\n--- Dispositivo ---")
    print(f"  Nombre       : {info.name}")
    print(f"  IP           : {info.ip}")
    print(f"  MAC          : {info.mac}")
    print(f"  Firmware     : {info.firmware_ver}")
    print(f"  Jugador      : {info.player_name} (#{info.player_number})")
    print(f"  Zona horaria : {info.timezone} ({info.time_offset})")
    if info.time_unix > 0:
        # TIMEU parece ser un timestamp Unix en ms/1000 o formato propio
        import datetime
        try:
            # Dividir por 1000 si es en ms
            ts = info.time_unix
            if ts > 1e12:
                ts = ts / 1000
            dt = datetime.datetime.fromtimestamp(ts, tz=datetime.timezone.utc)
            print(f"  Hora inicio  : {dt.strftime('%Y-%m-%d %H:%M:%S %Z')}")
        except (ValueError, OSError):
            print(f"  TIMEU raw    : {info.time_unix}")

    # Sensores
    print(f"\n--- Sensores ({len(sensors)}) ---")
    for s in sensors:
        status = "✔" if s.enabled else "✘"
        channels_str = ", ".join(
            f"{ch.name}(code={ch.code}, unit={ch.unit})" for ch in s.channels
        )
        print(f"  {status} {s.name} (code={s.code}, type={s.sensor_type}) "
              f"→ {s.magnitude}")
        if channels_str:
            print(f"    Canales: {channels_str}")

    # Estructura del archivo
    print(f"\n--- Estructura del archivo ---")
    print(f"  Tamaño total    : {file_size:,} bytes ({file_size/1024/1024:.2f} MB)")
    print(f"  Cabecera XML    : {binary_start:,} bytes")
    print(f"  Datos binarios  : {file_size - binary_start:,} bytes")

    # Datos HRM
    print(f"\n--- Sensor HRM ---")
    if not samples:
        print("  ✘ No se encontraron datos HRM.")
        return

    valid_rr = [s.rr_interval for s in samples if not math.isnan(s.rr_interval)]
    all_hr = [s.heart_rate for s in samples]

    # Duración
    duration_ms = samples[-1].timestamp_ms - samples[0].timestamp_ms
    duration_s = duration_ms / 1000
    total_beats = samples[-1].beat_count - samples[0].beat_count

    print(f"  Registros HRM   : {len(samples)}")
    print(f"  Intervalos RR   : {len(valid_rr)} válidos "
          f"({len(samples) - len(valid_rr)} NaN)")
    print(f"  Duración        : {duration_s:.1f} s ({duration_s/60:.1f} min)")
    print(f"  Latidos totales : {total_beats}")

    # Estadísticas HR
    if all_hr:
        print(f"\n  HR (bpm):")
        print(f"    Min  : {min(all_hr):.0f}")
        print(f"    Max  : {max(all_hr):.0f}")
        print(f"    Media: {sum(all_hr)/len(all_hr):.1f}")

    # Estadísticas RR
    if valid_rr:
        mean_rr = sum(valid_rr) / len(valid_rr)
        print(f"\n  Intervalos R-R (ms):")
        print(f"    Min  : {min(valid_rr):.1f}")
        print(f"    Max  : {max(valid_rr):.1f}")
        print(f"    Media: {mean_rr:.1f}")
        print(f"    HR calculado desde RR medio: {60000/mean_rr:.1f} bpm")

        # Filtrado básico de artefactos
        physiological_rr = [rr for rr in valid_rr if 300 <= rr <= 2000]
        artifacts = len(valid_rr) - len(physiological_rr)
        if artifacts > 0:
            print(f"\n  ⚠ Artefactos detectados: {artifacts} intervalos fuera "
                  f"de rango fisiológico (300–2000 ms)")
            outliers = [rr for rr in valid_rr if rr < 300 or rr > 2000]
            print(f"    Ejemplos: {outliers[:10]}")

    # Resumen HR de bajo nivel
    if summary_hr:
        hrs = [h for _, h in summary_hr]
        dur_sum = (summary_hr[-1][0] - summary_hr[0][0]) / 1000
        print(f"\n  Canal resumen HR (0x2A):")
        print(f"    {len(summary_hr)} muestras, {dur_sum:.0f}s")
        print(f"    HR: {min(hrs):.0f}–{max(hrs):.0f} bpm, "
              f"media={sum(hrs)/len(hrs):.1f}")


# ═══════════════════════════════════════════════════
# Main
# ═══════════════════════════════════════════════════

def main() -> None:
    parser = argparse.ArgumentParser(
        description="Parser de archivos .qul (RealTrack / WIMU / SPRO)"
    )
    parser.add_argument("file", type=Path, help="Ruta al archivo .qul")
    parser.add_argument(
        "--export", "-e",
        choices=["csv", "rr", "both", "none"],
        default="none",
        help="Formato de exportación: csv (todos los datos HRM), "
             "rr (solo intervalos RR), both (ambos), none (solo inspección)"
    )
    parser.add_argument(
        "--output-dir", "-o", type=Path, default=None,
        help="Directorio de salida para archivos exportados (default: mismo que el .qul)"
    )
    parser.add_argument(
        "--hrm-code", type=int, default=None,
        help="Código del canal HRM (se autodetecta del XML si no se especifica)"
    )
    args = parser.parse_args()

    src = args.file.resolve()
    if not src.is_file():
        print(f"ERROR: No se encuentra: {src}", file=sys.stderr)
        sys.exit(1)

    print(f"⚙ Leyendo: {src}")
    data = src.read_bytes()
    print(f"  Tamaño: {len(data):,} bytes")

    # 1. Parsear cabecera XML
    print("\n📋 Parseando cabecera XML...")
    info, sensors, binary_start = parse_xml_header(data)
    print(f"  Dispositivo: {info.name} (firmware {info.firmware_ver})")
    print(f"  Sensores: {len(sensors)}")
    print(f"  Inicio datos binarios: offset {binary_start} (0x{binary_start:X})")

    # 2. Detectar código del canal HRM
    if args.hrm_code is not None:
        hrm_code = args.hrm_code
    else:
        hrm_code = find_hrm_channel_code(sensors)
    summary_code = find_summary_channel_code(sensors)

    if hrm_code == -1:
        print("\n⚠ No se encontró sensor HRM en la cabecera XML.")
        print("  Sensores disponibles:")
        for s in sensors:
            print(f"    {s.name} (code={s.code})")
        print("  Usa --hrm-code CÓDIGO para especificar manualmente.")
        sys.exit(1)

    print(f"  Canal HRM: code=0x{hrm_code:X} ({hrm_code})")

    # 3. Parsear datos binarios
    print(f"\n📊 Parseando datos binarios ({(len(data) - binary_start)/1024/1024:.1f} MB)...")
    target_codes = {hrm_code, summary_code}
    records = parse_binary_records(data, binary_start, target_codes)
    print(f"  Registros extraídos: {len(records)}")

    # 4. Extraer muestras HRM
    samples = extract_hrm_samples(records, hrm_code)
    summary_hr = extract_summary_hr(records, summary_code)

    # 5. Informe
    print_inspection_report(info, sensors, samples, summary_hr,
                            binary_start, len(data))

    # 6. Exportar
    if args.export != "none" and samples:
        out_dir = args.output_dir or src.parent
        stem = src.stem

        if args.export in ("csv", "both"):
            export_hrm_csv(samples, out_dir / f"{stem}_hrm.csv", info)

        if args.export in ("rr", "both"):
            export_rr_intervals_csv(samples, out_dir / f"{stem}_rr.csv")

    print("\n✔ Completado.")


if __name__ == "__main__":
    main()
