"""Detector de voz ligero (sin dependencias extra, solo numpy).

Distingue voz humana de:
  * silencio / ruido de fondo bajo (umbral adaptativo sobre el piso de ruido)
  * tonos de llamada (ringback) y tonos DTMF/ocupado: energia concentrada en
    pocos bins de la FFT => "tonal", se descarta.
"""
from collections import deque

import numpy as np


class VoiceDetector:
    def __init__(self, samplerate=16000, sensitivity=5):
        self.sr = samplerate
        self.set_sensitivity(sensitivity)
        self._n = 0
        self._init_frames = 0
        self.floor = -70.0
        self.last_db = -90.0
        self.speechy = False
        self.voice = False
        self.hist = deque(maxlen=25)
        self.need = 10

    # -- configuracion ----------------------------------------------------
    def set_sensitivity(self, s):
        """s: 1 (poco sensible) .. 10 (muy sensible)."""
        s = max(1.0, min(10.0, float(s)))
        self.margin = 20.0 - 1.6 * s          # dB sobre el piso de ruido
        self.abs_min = -58.0 - (s - 5.0) * 1.5  # dBFS minimos absolutos

    def reset(self):
        """Llamar al iniciar cada llamada (conserva el piso de ruido)."""
        self.hist.clear()
        self.voice = False
        self.speechy = False

    # -- procesamiento ----------------------------------------------------
    def _prepare(self, n):
        self._n = n
        self._win = np.hanning(n).astype(np.float32)
        freqs = np.fft.rfftfreq(n, 1.0 / self.sr)
        self._band = (freqs >= 250) & (freqs <= 3800)
        dur = n / float(self.sr)
        self.hist = deque(maxlen=max(4, int(round(0.75 / dur))))
        self.need = max(2, int(round(0.30 / dur)))

    def process(self, x):
        x = np.asarray(x, dtype=np.float32)
        n = len(x)
        if n < 64:
            return self.voice
        if n != self._n:
            self._prepare(n)

        rms = float(np.sqrt(np.mean(x * x))) + 1e-10
        db = max(-100.0, 20.0 * np.log10(rms))
        self.last_db = db

        spec = np.abs(np.fft.rfft(x * self._win)) ** 2
        tot = float(spec.sum()) + 1e-20
        b = spec[self._band]
        eb = float(b.sum()) + 1e-20
        band_ratio = eb / tot
        top = float(np.sort(b)[-8:].sum()) / eb
        tonal = top > 0.92

        loud = db > self.floor + self.margin and db > self.abs_min
        self.speechy = bool(loud and band_ratio > 0.45 and not tonal)

        # piso de ruido: baja rapido, sube lento y solo con audio "no fuerte"
        if self._init_frames < 40:           # calibracion inicial rapida
            self._init_frames += 1
            self.floor += 0.2 * (db - self.floor)
        elif db < self.floor:
            self.floor = 0.8 * self.floor + 0.2 * db
        elif not loud:
            self.floor += 0.01 * (db - self.floor)
        self.floor = max(-90.0, min(-35.0, self.floor))

        self.hist.append(self.speechy)
        self.voice = sum(self.hist) >= self.need
        return self.voice
