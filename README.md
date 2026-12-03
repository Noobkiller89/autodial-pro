# AutoDial PRO

**A portable Windows predictive-style auto-dialer with real-time human-voice detection.** It drives a SIP softphone (MicroSIP, Zoiper or any softphone via screen coordinates/images), decides in real time whether a person, a voicemail, a busy tone or nothing answered, and hands the live call to a human operator the moment a person picks up.

Single-file Tkinter application (`autodialpro.py`, ~3,500 lines) packaged to a standalone `.exe` with PyInstaller (`build.bat`). The user interface and the original docs (`LEEME.md`) are in Spanish.

## Features

- **Contact lists:** import xlsx / csv / txt; auto-detects the phone and name columns, normalizes numbers, removes duplicates and invalid entries; do-not-call list and resumable progress (never re-dials someone who already answered).
- **Voice activity detection (`vad.py`):** analyses the *shape of the audio spectrum*, not just loudness, so ringback tones, busy tones and DTMF are ignored while human speech is detected. Test it with `python test_vad.py`.
- **Call outcome classification:** answered / voicemail (answered but silent) / busy / rejected / no answer, combining softphone events (`adp_event.py`, called from MicroSIP's event hooks) with audio analysis.
- **Operator hand-off:** when a human answers, it plays an alert and pauses so the operator can talk; global hotkeys (`Ctrl+P` pause, `Ctrl+R` resume, `Ctrl+N` next, `Ctrl+X` do-not-call, `Ctrl+Alt+F` stop).
- **Softphone adapters:** MicroSIP auto-configuration (event hooks, backs up its `.ini`), plus coordinate-calibration and image-matching modes for other softphones (`zoiper_tap.py`).
- **Audio routing:** VB-Cable, stereo mix, or a UDP audio bridge from a companion mobile bot, so the operator can answer from a phone.
- **Remote control:** local UDP commands (`release`, `next`, `stop`, `pause`, `dnc`) and an optional HTTP notification to a companion service on `127.0.0.1`.
- **Reporting:** per-day CSV call logs and result spreadsheets; optional messaging/payment-reminder tabs (`mensajeria_tabs.py`, `mensaje_pago.py`) with placeholder links.

## Run

```powershell
pip install openpyxl numpy sounddevice pyautogui
python autodialpro.py
```

Or build the single-file executable with `build.bat`.

## Notes

- Operational data (contact lists, call logs, configuration) is intentionally not part of this repository.
- Optional integrations (external collections console, Telegram Web, WhatsApp bot) were removed from this public version; the app degrades gracefully without them.
- Use only on lists of people who have consented to be contacted and respect local telemarketing law.

## License

MIT — see [LICENSE](LICENSE).
