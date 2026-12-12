// 120 BPM, ten bars. Each sound is generated at 48 kHz.
export function score() {
  const rate = 48000,
    audio = new Float32Array(40 * rate);
  const sin = (x) => Math.sin(2 * Math.PI * x),
    hz = (n) => 440 * 2 ** ((n - 69) / 12);
  let seed = 155;
  function sound(time, length, pan, fn) {
    let last = 0;
    for (let i = 0; i < length * rate; i++) {
      const j = (Math.round(time * rate) + i) * 2;
      if (j >= audio.length) break;
      seed = (Math.imul(1664525, seed) + 1013904223) >>> 0;
      const n = seed / 2147483648 - 1,
        t = i / rate;
      let v = fn(t, n, last) * Math.min(1, (length - t) * 90);
      last = n;
      audio[j] += v * (1 - pan);
      audio[j + 1] += v * (1 + pan);
    }
  }
  const chords = [
    [50, 57, 61, 64, 66],
    [45, 52, 59, 61, 64],
    [47, 54, 57, 61, 66],
    [42, 49, 57, 61, 64],
  ];
  for (let b = 0; b < 10; b++) {
    let [root, ...notes] = chords[b === 9 ? 0 : b % 4],
      at = b * 2;
    notes.forEach((note, i) => {
      const f = hz(note);
      sound(
        at + 0.016 * i,
        2.42,
        0.23 * (i - 1.5),
        (t) => 0.074 * (1 - Math.exp(-30 * t)) * Math.exp(-1.8 * t) * (sin(f * t) + 0.64 * sin(f * 1.003 * t)),
      );
    });
    for (let beat of b === 9 ? [0] : [0, 0.75, 1, 1.625]) {
      let f = hz(root - 12 + (beat === 1.625 ? 12 : 0));
      sound(
        at + beat,
        beat === 0 ? 0.64 : 0.32,
        0,
        (t) => 0.32 * (1 - Math.exp(-110 * t)) * Math.exp(-4 * t) * (sin(f * t) + 0.33 * sin(2 * f * t)),
      );
    }
    for (let i of b === 9 ? [0, 1, 2] : [0, 3, 5, 6, 9, 12, 14]) {
      const f = hz(notes[([3, 1, 2, 0, 2, 1, 3, 2][i % 8] + b) % 4] + 12);
      for (let d = 0; d < 3; d++)
        sound(
          at + i * 0.125 + d * 0.375,
          1,
          (d - 1) * 0.35,
          (t) =>
            0.126 *
            0.36 ** d *
            Math.min(t * 320, 1) *
            Math.exp(-7 * t) *
            sin(f * t + 0.23 * sin(f * 2 * t) * Math.exp(-11 * t)),
        );
    }
    for (let i = 0; i < 16; i++) {
      let time = at + i * 0.125;
      if (time > 17.5) break;
      if (i === 0 || i === 8 || (i === 11 && b % 2))
        sound(time, 0.42, 0, (t) => 0.62 * Math.exp(-10 * t) * sin(52 * t + 2.75 * (1 - Math.exp(-44 * t))));
      if (i % 8 === 4 && b > 0)
        sound(
          time,
          0.2,
          0.08,
          (t, n, p) => 0.2 * (n + 0.28 * p) * Math.exp(-23 * t) + 0.09 * sin(172 * t) * Math.exp(-40 * t),
        );
      if (i % 4 === 2 || (i % 4 === 3 && b % 2))
        sound(time, 0.11, i % 2 ? 0.32 : -0.32, (t, n, p) => 0.085 * (n - p) * Math.exp(-53 * t));
    }
  }
  for (const at of [2.85, 7, 9, 13.25, 17]) {
    let lp = 0;
    sound(at - 0.48, 0.81, 0, (t, n) => {
      lp += 0.16 * (n - lp);
      return 0.34 * lp * Math.exp(-((t - 0.48) ** 2) / 0.035);
    });
  }
  for (let t of [3, 3.25, 3.5, 3.75, 4, 4.25, 4.5, 4.75, 5, 10.43, 11.1, 11.32])
    sound(t, 0.06, 0, (x, n) => 0.18 * (n + sin(980 * x)) * Math.exp(-111 * x));
  for (let i = 0; i < audio.length; i++)
    audio[i] = 0.89 * Math.tanh(audio[i] * 1.5) * Math.min(1, (audio.length - i) / 70000);
  return Buffer.from(audio.buffer);
}
