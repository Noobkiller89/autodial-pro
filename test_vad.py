"""Prueba del detector de voz con audio sintetico (tono de llamada) y voz TTS de Windows."""
import os
import subprocess
import sys
import wave

import numpy as np

from vad import VoiceDetector

SR = 16000
HERE = os.path.dirname(os.path.abspath(__file__))
TMP = os.environ.get("TEMP", HERE)


def tts_wav(text, path):
    ps = (
        "Add-Type -AssemblyName System.Speech;"
        "$s=New-Object System.Speech.Synthesis.SpeechSynthesizer;"
        f"$s.SetOutputToWaveFile('{path}');$s.Speak('{text}');$s.Dispose()"
    )
    subprocess.run(["powershell", "-NoProfile", "-Command", ps], check=True)


def load_wav(path):
    with wave.open(path, "rb") as w:
        sr, ch, sw = w.getframerate(), w.getnchannels(), w.getsampwidth()
        raw = w.readframes(w.getnframes())
    x = np.frombuffer(raw, dtype=np.int16 if sw == 2 else np.uint8).astype(np.float32)
    x = (x / 32768.0) if sw == 2 else (x - 128) / 128.0
    if ch > 1:
        x = x.reshape(-1, ch).mean(axis=1)
    if sr != SR:  # remuestreo lineal simple
        t = np.arange(0, len(x) / sr, 1.0 / SR)
        x = np.interp(t, np.arange(len(x)) / sr, x).astype(np.float32)
    return x


def run(name, x, expect):
    det = VoiceDetector(SR, 5)
    n = int(SR * 0.03)
    first = None
    voiced_frames = 0
    for i in range(0, len(x) - n, n):
        if det.process(x[i:i + n]):
            voiced_frames += 1
            if first is None:
                first = i / SR
    ok = (first is not None) == expect
    print(f"{'OK ' if ok else 'FALLO'} {name:34s} voz={'si' if first is not None else 'no'}"
          f"{'' if first is None else f' (t={first:.2f}s)'}  frames_voz={voiced_frames}")
    return ok


def noise(sec, amp):
    return (np.random.randn(int(SR * sec)) * amp).astype(np.float32)


def tone(freqs, sec, amp):
    t = np.arange(int(SR * sec)) / SR
    return (sum(np.sin(2 * np.pi * f * t) for f in freqs) * amp / len(freqs)).astype(np.float32)


def ring_cadence(freqs, on, off, cycles, amp):
    out = []
    for _ in range(cycles):
        out += [tone(freqs, on, amp), np.zeros(int(SR * off), np.float32)]
    return np.concatenate(out)


def main():
    results = []
    bg = noise(1.0, 0.002)  # ruido de fondo bajo (~-54 dBFS)

    results.append(run("silencio digital", np.zeros(SR * 4, np.float32), False))
    results.append(run("ruido de fondo bajo", noise(4, 0.002), False))
    results.append(run("ringback 425Hz (cadencia 1s/4s)",
                       np.concatenate([bg, ring_cadence([425], 1.0, 4.0, 2, 0.3)]), False))
    results.append(run("ringback 440+480Hz fuerte",
                       np.concatenate([bg, ring_cadence([440, 480], 2.0, 4.0, 2, 0.6)]), False))
    results.append(run("tono de ocupado 480+620Hz",
                       np.concatenate([bg, ring_cadence([480, 620], 0.5, 0.5, 6, 0.4)]), False))

    wav = os.path.join(TMP, "adp_tts.wav")
    try:
        tts_wav("Hola, buenas tardes. Le habla Pedro, quien contesta por favor.", wav)
        v = load_wav(wav)
        v = v / (np.abs(v).max() + 1e-9) * 0.25
        results.append(run("voz TTS (limpia)", np.concatenate([bg, v]), True))
        results.append(run("voz TTS tras 5s de ringback",
                           np.concatenate([bg, ring_cadence([425], 1.0, 4.0, 1, 0.3), v]), True))
        results.append(run("voz TTS baja con ruido",
                           np.concatenate([noise(1, 0.002), v * 0.3 + noise(len(v) / SR, 0.002)]), True))
    except Exception as e:  # TTS no disponible
        print("TTS no disponible:", e)

    print("\nRESULTADO:", "TODO OK" if all(results) else "HAY FALLOS")
    sys.exit(0 if all(results) else 1)


if __name__ == "__main__":
    main()
