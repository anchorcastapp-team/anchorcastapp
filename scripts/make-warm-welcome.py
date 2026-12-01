"""Reproducible, original instrumental bed for AnchorCast. No sampled recordings.
Requires Python + numpy and FFmpeg only to recreate this development asset.
The app itself does not require Python for recording/voiceover preparation.
"""
import math, subprocess, tempfile, wave
from pathlib import Path
import numpy as np
ROOT = Path(__file__).resolve().parents[1]
RATE, SECONDS = 44100, 48
signal = np.zeros(RATE * SECONDS, dtype=np.float64)
def add(start, seconds, note, level, kind):
    count = min(int(seconds * RATE), len(signal) - int(start * RATE))
    t = np.arange(count) / RATE
    f = 440 * 2 ** ((note - 69) / 12)
    if kind == 'pad':
        env = np.minimum(t / 1.8, 1) * np.minimum((seconds - t) / 2.5, 1)
        tone = (.8 * np.sin(2 * math.pi * f * t + .13 * np.sin(2 * math.pi * .2 * t)) + .13 * np.sin(2 * math.pi * 2 * f * t) + .04 * np.sin(2 * math.pi * 3 * f * t))
    else:
        env = (1 - np.exp(-t * 80)) * np.exp(-t / 1.25) * np.minimum((seconds-t) / .2, 1)
        tone = np.sin(2 * math.pi * f * t) + .2 * np.sin(2 * math.pi * 2 * f * t) + .08 * np.sin(2 * math.pi * 3 * f * t)
    offset = int(start * RATE)
    signal[offset:offset+count] += level * env * tone
chords = [(48, 55, 59, 64), (43, 55, 59, 64), (45, 55, 60, 64), (41, 53, 57, 60)]
for i, chord in enumerate(chords):
    for n in chord: add(i * 12, 12, n, .07, 'pad')
    for j, n in enumerate([chord[1]+12, chord[2]+12, chord[3]+12, chord[2]+12]):
        add(i * 12 + 1.2 + j * 2.6, 3.5, n, .08, 'pluck')
signal *= np.minimum(np.arange(len(signal))/RATE/2,1)*np.minimum((len(signal)-np.arange(len(signal)))/RATE/2,1)
signal = np.clip(signal, -.9, .9)
# Reuse the existing shared assets folder, including older capitalized projects.
audio_dir = ROOT/'assets/audio'
if not audio_dir.exists() and (ROOT/'assets/Audio').is_dir():
    audio_dir = ROOT/'assets/Audio'
out = audio_dir/'warm-welcome.mp3'
out.parent.mkdir(parents=True, exist_ok=True)
with tempfile.TemporaryDirectory() as d:
    temp = Path(d)/'warm.wav'
    with wave.open(str(temp), 'wb') as w:
        w.setnchannels(1); w.setsampwidth(2); w.setframerate(RATE); w.writeframes((signal*32767).astype('<i2').tobytes())
    subprocess.run(['ffmpeg','-v','error','-i',str(temp),'-af','loudnorm=I=-18:TP=-2:LRA=7','-ar','44100','-ac','1','-c:a','libmp3lame','-b:a','128k','-map_metadata','-1','-metadata','title=Warm Welcome — AnchorCast instrumental bed','-y',str(out)],check=True)
print(out)
