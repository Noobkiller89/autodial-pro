"""Captura SOLO el audio que reproduce un programa (Zoiper) y lo manda a AutoDial por UDP local.

Usa la captura de audio por proceso de Windows 10 2004+/11 (process loopback): no mezcla Meet, Companion ni
nada mas, y no cambia ninguna configuracion de audio. Salida: int16 mono 16 kHz -> 127.0.0.1:AUDIO_PORT
(la entrada "Companion bot" de AutoDial). Se ejecuta con un Python que tenga comtypes y numpy.

    python zoiper_tap.py [--pid N] [--puerto 9930] [--prueba SEG]
"""
import argparse, ctypes, socket, sys, threading, time
from ctypes import POINTER, Structure, byref, c_uint8, c_uint16, c_uint32, c_uint64, c_void_p, c_longlong, c_ulong, wintypes

import numpy as np
sys.coinit_flags = 0          # COM multihilo (MTA) antes de importar comtypes
import comtypes
from comtypes import COMMETHOD, GUID, HRESULT, IUnknown, COMObject

AUDIO_PORT_DEFECTO = 9930


class IAgileObject(IUnknown):
    _iid_ = GUID("{94ea2b94-e9cc-49e0-c0ff-ee64ca8f5b90}")
    _methods_ = []


class IActivateAudioInterfaceAsyncOperation(IUnknown):
    _iid_ = GUID("{72A22D78-CDE4-431D-B8CC-843A71199B6D}")
    _methods_ = [COMMETHOD([], HRESULT, "GetActivateResult",
                           (["out"], POINTER(HRESULT), "activateResult"),
                           (["out"], POINTER(POINTER(IUnknown)), "activatedInterface"))]


class IActivateAudioInterfaceCompletionHandler(IUnknown):
    _iid_ = GUID("{41D949AB-9862-444A-80F6-C261334DA5EB}")
    _methods_ = [COMMETHOD([], HRESULT, "ActivateCompleted",
                           (["in"], POINTER(IActivateAudioInterfaceAsyncOperation), "activateOperation"))]


class WAVEFORMATEX(Structure):
    _fields_ = [("wFormatTag", c_uint16), ("nChannels", c_uint16), ("nSamplesPerSec", c_uint32),
                ("nAvgBytesPerSec", c_uint32), ("nBlockAlign", c_uint16), ("wBitsPerSample", c_uint16),
                ("cbSize", c_uint16)]


class IAudioClient(IUnknown):
    _iid_ = GUID("{1CB9AD4C-DBFA-4c32-B178-C2F568A703B2}")
    _methods_ = [
        COMMETHOD([], HRESULT, "Initialize", (["in"], c_uint32, "ShareMode"), (["in"], c_uint32, "StreamFlags"),
                  (["in"], c_longlong, "hnsBufferDuration"), (["in"], c_longlong, "hnsPeriodicity"),
                  (["in"], POINTER(WAVEFORMATEX), "pFormat"), (["in"], c_void_p, "AudioSessionGuid")),
        COMMETHOD([], HRESULT, "GetBufferSize", (["out"], POINTER(c_uint32), "pNumBufferFrames")),
        COMMETHOD([], HRESULT, "GetStreamLatency", (["out"], POINTER(c_longlong), "phnsLatency")),
        COMMETHOD([], HRESULT, "GetCurrentPadding", (["out"], POINTER(c_uint32), "pNumPaddingFrames")),
        COMMETHOD([], HRESULT, "IsFormatSupported", (["in"], c_uint32, "ShareMode"),
                  (["in"], POINTER(WAVEFORMATEX), "pFormat"), (["out"], POINTER(c_void_p), "ppClosestMatch")),
        COMMETHOD([], HRESULT, "GetMixFormat", (["out"], POINTER(c_void_p), "ppDeviceFormat")),
        COMMETHOD([], HRESULT, "GetDevicePeriod", (["out"], POINTER(c_longlong), "phnsDefault"),
                  (["out"], POINTER(c_longlong), "phnsMinimum")),
        COMMETHOD([], HRESULT, "Start"),
        COMMETHOD([], HRESULT, "Stop"),
        COMMETHOD([], HRESULT, "Reset"),
        COMMETHOD([], HRESULT, "SetEventHandle", (["in"], c_void_p, "eventHandle")),
        COMMETHOD([], HRESULT, "GetService", (["in"], POINTER(GUID), "riid"),
                  (["out"], POINTER(POINTER(IUnknown)), "ppv")),
    ]


class IAudioCaptureClient(IUnknown):
    _iid_ = GUID("{C8ADBD64-E71E-48a0-A4DE-185C395CD317}")
    _methods_ = [
        COMMETHOD([], HRESULT, "GetBuffer", (["out"], POINTER(POINTER(c_uint8)), "ppData"),
                  (["out"], POINTER(c_uint32), "pNumFramesToRead"), (["out"], POINTER(c_uint32), "pdwFlags"),
                  (["out"], POINTER(c_uint64), "pu64DevicePosition"), (["out"], POINTER(c_uint64), "pu64QPCPosition")),
        COMMETHOD([], HRESULT, "ReleaseBuffer", (["in"], c_uint32, "NumFramesRead")),
        COMMETHOD([], HRESULT, "GetNextPacketSize", (["out"], POINTER(c_uint32), "pNumFramesInNextPacket")),
    ]


class _Handler(COMObject):
    _com_interfaces_ = [IActivateAudioInterfaceCompletionHandler, IAgileObject]

    def __init__(self):
        super().__init__()
        self.listo = threading.Event()
        self.op = None

    def ActivateCompleted(self, activateOperation):
        self.op = activateOperation
        self.listo.set()
        return 0


class PROPVARIANT_BLOB(Structure):
    _fields_ = [("vt", c_uint16), ("r1", c_uint16), ("r2", c_uint16), ("r3", c_uint16),
                ("cbSize", c_ulong), ("pBlob", c_void_p)]


class PROCESS_LOOPBACK(Structure):
    _fields_ = [("ActivationType", c_uint32), ("TargetProcessId", c_uint32), ("ProcessLoopbackMode", c_uint32)]


def abrir_captura(pid):
    """Devuelve (audio_client, capture_client, frecuencia, canales) para el audio del proceso `pid` y sus hijos."""
    params = PROCESS_LOOPBACK(1, pid, 0)                       # PROCESS_LOOPBACK, INCLUDE_TARGET_PROCESS_TREE
    pv = PROPVARIANT_BLOB(65, 0, 0, 0, ctypes.sizeof(params), ctypes.cast(byref(params), c_void_p))   # VT_BLOB
    h = _Handler()
    op = POINTER(IActivateAudioInterfaceAsyncOperation)()
    fn = ctypes.OleDLL("mmdevapi.dll").ActivateAudioInterfaceAsync
    fn.argtypes = [wintypes.LPCWSTR, POINTER(GUID), c_void_p, c_void_p, POINTER(POINTER(IActivateAudioInterfaceAsyncOperation))]
    hr = fn("VAD\\Process_Loopback", byref(IAudioClient._iid_), byref(pv),
            h.QueryInterface(IActivateAudioInterfaceCompletionHandler), byref(op))
    if hr:
        raise OSError(f"ActivateAudioInterfaceAsync fallo: 0x{hr & 0xffffffff:08x}")
    if not h.listo.wait(5):
        raise TimeoutError("la activacion de audio no respondio")
    res, iface = h.op.GetActivateResult()
    if res:
        raise OSError(f"GetActivateResult: 0x{res & 0xffffffff:08x}")
    client = iface.QueryInterface(IAudioClient)
    fmt = WAVEFORMATEX(1, 2, 48000, 48000 * 4, 4, 16, 0)
    # LOOPBACK | AUTOCONVERTPCM | SRC_DEFAULT_QUALITY
    client.Initialize(0, 0x00020000 | 0x80000000 | 0x08000000, 2000000, 0, byref(fmt), None)
    cap = client.GetService(byref(IAudioCaptureClient._iid_)).QueryInterface(IAudioCaptureClient)
    client.Start()
    return client, cap, 48000, 2


def a_16k_mono(buf, canales):
    x = np.frombuffer(buf, dtype="<i2").astype(np.float32)
    if canales == 2:
        x = x[: len(x) // 2 * 2].reshape(-1, 2).mean(axis=1)
    n = len(x) // 3 * 3
    return x[:n].reshape(-1, 3).mean(axis=1).astype("<i2")          # 48 kHz -> 16 kHz


def pid_zoiper():
    import subprocess
    out = subprocess.run(["powershell", "-NoProfile", "-Command",
                          "(Get-CimInstance Win32_Process -Filter \"Name='Zoiper5.exe'\" | Where-Object "
                          "{ $_.CommandLine -notmatch '--type=' } | Select -First 1).ProcessId"],
                         capture_output=True, text=True, creationflags=0x08000000).stdout.strip()
    return int(out) if out.isdigit() else 0


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pid", type=int, default=0)
    ap.add_argument("--puerto", type=int, default=AUDIO_PORT_DEFECTO)
    ap.add_argument("--puertos", default="", help="varios destinos separados por coma (sustituye a --puerto)")
    ap.add_argument("--prueba", type=float, default=0, help="solo mide durante N segundos e imprime el nivel")
    a = ap.parse_args()
    pid = a.pid or pid_zoiper()
    if not pid:
        sys.exit("No encuentro el proceso de Zoiper")
    client, cap, sr, ch = abrir_captura(pid)
    print(f"capturando el audio del proceso {pid}", flush=True)
    sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    destinos = [int(x) for x in a.puertos.split(",") if x.strip()] or [a.puerto]
    t0, picos = time.time(), []
    while True:
        n = cap.GetNextPacketSize()
        if n == 0:
            time.sleep(0.01)
        else:
            data, frames, flags, _, _ = cap.GetBuffer()
            nbytes = frames * ch * 2
            raw = ctypes.string_at(data, nbytes) if not (flags & 2) else bytes(nbytes)    # 2 = SILENT
            cap.ReleaseBuffer(frames)
            pcm = a_16k_mono(raw, ch)
            if a.prueba:
                picos.append(int(np.abs(pcm).max()) if len(pcm) else 0)
            else:
                b = pcm.tobytes()
                for i in range(0, len(b), 4096):
                    for d in destinos:
                        sock.sendto(b[i:i + 4096], ("127.0.0.1", d))
        if a.prueba and time.time() - t0 >= a.prueba:
            print("paquetes:", len(picos), "pico max:", max(picos) if picos else 0)
            break


if __name__ == "__main__":
    main()
