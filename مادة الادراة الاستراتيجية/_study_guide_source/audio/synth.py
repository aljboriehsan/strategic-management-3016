"""Synthesise a mixed Arabic/English study script with two Piper voices.

usage: synth.py script.txt out.wav [voices_dir/]
Paragraphs are separated by blank lines. Latin runs are read by the English
voice, everything else by the Arabic voice.
"""
import re
import sys
import wave

import numpy as np
from piper_tts import PiperVoice, SynthesisConfig

VOICES = sys.argv[3] if len(sys.argv) > 3 else "voices/"  # folder with the two Piper .onnx voices
AR = PiperVoice.load(VOICES + "ar_JO-kareem-medium.onnx")
EN = PiperVoice.load(VOICES + "en_US-lessac-medium.onnx")
SR = AR.config.sample_rate
assert EN.config.sample_rate == SR
AR_CFG = SynthesisConfig(length_scale=1.08)
EN_CFG = SynthesisConfig(length_scale=1.0)

LATIN = re.compile(r"[A-Za-z][A-Za-z0-9'’\-–/&,.() ]*[A-Za-z0-9)]|[A-Za-z]")
SENT = re.compile(r"(?<=[.؟!:؛])\s+")


def silence(sec):
    return np.zeros(int(SR * sec), dtype=np.float32)


def say(voice, cfg, text):
    text = text.strip(" ،,")
    if not re.search(r"\w", text):
        return None
    parts = [c.audio_float_array for c in voice.synthesize(text, syn_config=cfg)]
    if not parts:
        return None
    a = np.concatenate(parts).astype(np.float32)
    # trim leading/trailing near-silence, then normalise peak
    idx = np.where(np.abs(a) > 0.01)[0]
    if len(idx):
        a = a[max(idx[0] - 200, 0): idx[-1] + 400]
    peak = np.max(np.abs(a)) or 1.0
    return a * (0.85 / peak)


def sentence(text):
    out, pos = [], 0
    for m in LATIN.finditer(text):
        if m.start() > pos:
            out.append(("ar", text[pos:m.start()]))
        out.append(("en", m.group(0)))
        pos = m.end()
    if pos < len(text):
        out.append(("ar", text[pos:]))
    audio = []
    for kind, seg in out:
        a = say(AR, AR_CFG, seg) if kind == "ar" else say(EN, EN_CFG, seg)
        if a is not None:
            audio += [a, silence(0.12)]
    return audio


def main(src, dst):
    paras = [p.strip() for p in open(src, encoding="utf-8").read().split("\n\n") if p.strip()]
    audio = [silence(0.5)]
    for p in paras:
        for s in SENT.split(p.replace("\n", " ")):
            if s.strip():
                audio += sentence(s) + [silence(0.35)]
        audio.append(silence(0.7))
    a = np.concatenate(audio)
    with wave.open(dst, "wb") as w:
        w.setnchannels(1)
        w.setsampwidth(2)
        w.setframerate(SR)
        w.writeframes((np.clip(a, -1, 1) * 32767).astype(np.int16).tobytes())
    print(dst, round(len(a) / SR / 60, 2), "min")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
