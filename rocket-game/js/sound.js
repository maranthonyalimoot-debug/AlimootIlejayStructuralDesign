// Spoken prompts and simple synthesised sound effects. No audio files.
const Sound = (() => {
  let ctx = null, rumble = null, on = true;

  function unlock() {
    try {
      ctx ??= new (window.AudioContext || window.webkitAudioContext)();
      if (ctx.state !== 'running') ctx.resume()?.catch(() => {});
    } catch { ctx = null; }
  }

  function tone(freq, length = 0.16, type = 'triangle', to = freq, delay = 0, volume = 0.18) {
    if (!on || !ctx) return;
    const t = ctx.currentTime + delay, o = ctx.createOscillator(), g = ctx.createGain();
    o.type = type;
    o.frequency.setValueAtTime(freq, t);
    o.frequency.exponentialRampToValueAtTime(to, t + length);
    g.gain.setValueAtTime(volume, t);
    g.gain.exponentialRampToValueAtTime(0.001, t + length);
    o.connect(g).connect(ctx.destination);
    o.start(t);
    o.stop(t + length);
  }

  function engine(running) {
    if (rumble) { rumble.stop(); rumble = null; }
    if (!running || !on || !ctx) return;
    const buffer = ctx.createBuffer(1, ctx.sampleRate * 2, ctx.sampleRate), data = buffer.getChannelData(0);
    for (let i = 0; i < data.length; i++) data[i] = Math.random() * 2 - 1;
    const filter = ctx.createBiquadFilter(), g = ctx.createGain();
    rumble = ctx.createBufferSource();
    rumble.buffer = buffer;
    rumble.loop = true;
    filter.frequency.value = 260;
    g.gain.value = 0.2; // quiet enough for small ears, and for the voice to be heard
    rumble.connect(filter).connect(g).connect(ctx.destination);
    rumble.start();
  }

  function say(text) {
    const synth = window.speechSynthesis;
    if (!on || !synth) return;
    try {
      synth.cancel();
      const u = new SpeechSynthesisUtterance(text);
      u.lang = 'en-US';
      u.rate = 0.9;
      u.pitch = 1.25;
      synth.speak(u);
    } catch { /* the caption still shows the words */ }
  }

  const scale = [523, 587, 659, 784, 880, 1047, 1175, 1319];
  return {
    unlock, engine, say,
    set(value) { on = value; if (!on) { engine(false); window.speechSynthesis?.cancel(); } },
    snap: n => tone(260 + n * 70, 0.14, 'square', 420 + n * 70, 0, 0.08),
    pop: n => tone(scale[n % scale.length], 0.25),
    off: () => tone(500, 0.16, 'triangle', 220),
    beep: last => tone(last ? 880 : 440, last ? 0.5 : 0.2),
    slump: () => tone(330, 0.8, 'sawtooth', 90, 0, 0.07),
    boing: () => tone(180, 0.45, 'sine', 620, 0, 0.22),
    giggle: () => [0, 1, 2, 3].forEach(i => tone(900 + (i % 2) * 250, 0.08, 'sine', 1150, i * 0.09)),
    fanfare: () => [0, 2, 3, 5, 3, 5].forEach((n, i) => tone(scale[n], 0.3, 'triangle', scale[n], i * 0.16)),
  };
})();
