# AutoDial PRO 5.1

Marcador automático con detección de voz. **Portable**: `AutoDialPro.exe` es un solo archivo;
guarda su configuración, registros y listas "no llamar" en la misma carpeta donde lo pongas.

## Uso rápido
1. Abre `AutoDialPro.exe`.
2. **Abrir lista**: xlsx / csv / txt. Detecta solo la columna de teléfonos (y una de nombres si existe),
   limpia espacios/guiones y quita duplicados e inválidos.
3. **Ajustes → Configurar MicroSIP automáticamente** (una sola vez; guarda copia del .ini).
4. **Ajustes → Fuente de audio**: elige `CABLE Output` (VB-Cable) o `Mezcla estéreo`.
   En MicroSIP pon *Altavoz* = `CABLE Input` y, para oírlo tú, en Windows activa
   "Escuchar este dispositivo" en CABLE Output. Con `Mezcla estéreo` no necesitas cable.
5. **Iniciar**.

## Cómo decide el resultado
| Señal | Resultado |
|---|---|
| MicroSIP avisa *contestó* + se oye voz humana | **Contestó** → suena aviso y se **pausa** para que hables tú |
| Contestó pero sin voz en N seg | **Buzón** → cuelga solo |
| Da ocupado | **Ocupado** (siguiente al instante) |
| Cuelgan / rechazan antes de contestar | **Rechazada** |
| Nada en el tiempo máximo de timbre | **Sin respuesta** |

El detector ignora tonos de llamada, ocupado y DTMF (analiza la forma del espectro, no solo el volumen).
Si no usas MicroSIP o desactivas los eventos, decide solo por voz. Si desactivas la voz, cuelga a los N seg. fijos.

## Atajos globales
`Ctrl+P` pausar/reanudar · `Ctrl+R` terminé de hablar/continuar · `Ctrl+N` siguiente · `Ctrl+X` no llamar más a este · `Ctrl+Alt+F` detener

## Otros softphones
Método **Coordenadas** (calibras 3 puntos con F8) o **Imágenes** (capturas de los botones). Sin eventos: detección solo por voz.

## Archivos que genera (junto al .exe)
`autodialpro.json` ajustes · `registros\llamadas_AAAAMMDD.csv` · `registros\resultado_*.xlsx` · `no_llamar.txt` · `progreso.json` (no repite a quien ya contestó)

## Compilar
`build.bat` (ver requisitos en el archivo). `python test_vad.py` prueba el detector de voz.

## Contestar desde el celular (Companion bot)
Cuando una persona contesta, AutoDial PRO avisa a Companion bot (`POST http://127.0.0.1:8000/api/call/event`, ajuste `notify_companion`
y `companion_url` en `autodialpro.json`) y el celular suena como llamada. Desde el celular se envían órdenes a AutoDial por UDP local
`127.0.0.1:47832`: `release` (terminé de hablar, sigue), `next` (rechazar/saltar), `stop`, `pause`, `dnc`. Se ejecutan igual que los atajos.
Si Companion bot no está abierto, AutoDial funciona como siempre (el aviso falla en silencio).

### Fuente de audio «Companion bot (audio de la PC por UDP)»
Con MicroSIP sonando en los parlantes de Windows (y el micrófono de MicroSIP = CABLE Output, por donde entra tu voz desde el celular),
elige esta fuente en Ajustes: Companion bot captura los parlantes y le manda el audio a AutoDial por UDP `127.0.0.1:47834` mientras corre la campaña
(AutoDial le avisa con `campaign_start` / `campaign_end`). El detector de voz es el mismo.
