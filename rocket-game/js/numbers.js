// Mission 6, the number game: count things by touching them, then find the number.
// Each right answer adds a fuel tank, and five of them launch the rocket.
// `game` is the set of shared helpers that game.js passes in.
const Numbers = (() => {
  const WORDS = ['Zero', 'One', 'Two', 'Three', 'Four', 'Five', 'Six', 'Seven', 'Eight', 'Nine', 'Ten'];
  const THINGS = [['star', 'stars'], ['balloon', 'balloons'], ['planet', 'planets']];
  const ROUNDS = 5, BEAT = 0.95;
  const LIMITS = [5, 7, 10]; // counting goes higher each time the game is finished
  let game, level = 0, amounts, round, things, touched, choices, wrong, idle, beat, rise;

  const tiles = () => [...document.querySelectorAll('#numbers button')];
  const shuffle = list => list.map(v => [Math.random(), v]).sort((a, b) => a[0] - b[0]).map(p => p[1]);
  const upTo = (from, to) => Array.from({ length: to - from + 1 }, (_, i) => from + i);
  const name = () => THINGS[round % THINGS.length][amounts[round] === 1 ? 0 : 1];
  const hint = n => tiles().forEach((b, i) => b.classList.toggle('hint', n !== null && choices[i] === n));

  function start(g) {
    game = g;
    const top = LIMITS[level];
    amounts = shuffle(upTo(top - ROUNDS + 1, top)).sort((a, b) => Math.ceil(a / 3) - Math.ceil(b / 3)); // easier first
    round = 0; rise = 0; choices = [];
    ask();
  }

  function ask() {
    things = Array.from({ length: amounts[round] }, () => ({ label: 0 }));
    touched = 0; wrong = 0; idle = 0;
    hint(null);
    game.setPhase('counting');
    game.tell('Touch and count!', `Touch the ${name()} and count!`);
  }

  // Rows of up to four, centred, in the clear part of the sky.
  function spots() {
    const { W, H } = game.view(), tall = H > W, low = !tall && H < 500;
    const ground = H - (low ? 56 : tall ? 200 : 190), n = amounts[round];
    const across = n <= 4 ? Math.min(n, tall ? 3 : 4) : n === 5 || n === 6 ? 3 : 4, gap = Math.min(92, (W - 20) / 4);
    const mid = low ? W * 0.43 : W / 2, rows = Math.ceil(n / across);
    const top = low ? 104 : tall ? 132 : 130;
    return { W, H, tall, low, ground, r: gap * 0.38,
      rocketX: low ? W * 0.1 : tall ? W / 2 : W * 0.2,
      size: tall ? Math.min(0.62, (ground - top - gap * 3) / 506) : Math.min(0.75, (ground - 80) / 506),
      at: things.map((_, i) => {
        const row = Math.floor(i / across), inRow = row === rows - 1 ? n - across * (rows - 1) : across;
        return [mid + (i % across - (inRow - 1) / 2) * gap, top + row * gap];
      }) };
  }

  function touch(x, y) {
    if (game.phase() !== 'counting') return;
    const s = spots();
    const near = s.at.map(([a, b], i) => [Math.hypot(a - x, b - y), i]).filter(([, i]) => !things[i].label).sort((a, b) => a[0] - b[0])[0];
    if (!near || near[0] > s.r + 26) return;
    idle = 0;
    things[near[1]].label = ++touched;
    Sound.pop(touched - 1);
    game.tell(WORDS[touched] + '!');
    if (touched === things.length) game.setPhase('counted');
  }

  function offer() {
    const n = amounts[round], top = LIMITS[level];
    const others = shuffle(upTo(Math.max(1, n - 2), Math.min(top, n + 2)).filter(v => v !== n)).slice(0, 2);
    choices = shuffle([n, ...others]);
    tiles().forEach((b, i) => { b.textContent = choices[i]; b.setAttribute('aria-label', WORDS[choices[i]]); });
    idle = 0;
    game.setPhase('choose');
    game.tell('How many?', `How many ${THINGS[round % THINGS.length][1]}?`);
  }

  function pick(i) {
    if (game.phase() !== 'choose') return;
    const n = amounts[round];
    idle = 0;
    if (choices[i] !== n) {
      Sound.off();
      game.tell(`That's ${WORDS[choices[i]].toLowerCase()}!`, `That's ${WORDS[choices[i]].toLowerCase()}! Can you find ${WORDS[n].toLowerCase()}?`);
      if (++wrong >= 2) hint(n);
      return;
    }
    hint(null);
    Sound.fanfare();
    const s = spots();
    s.at.forEach(([x, y]) => game.burst(x, y, '#ffe680'));
    game.setPhase('right');
    game.tell(`Yes! ${WORDS[n]} ${name()}!`);
    round++;
  }

  function update(dt) {
    const phase = game.phase(), since = game.since();
    idle += dt;
    if (phase === 'counting' && idle > 8) { idle = 0; game.tell('Touch and count!'); }
    if (phase === 'counted' && since > 1.1) offer();
    if (phase === 'choose' && idle > 9) { idle = 0; hint(amounts[round]); game.tell('How many?'); }
    if (phase === 'right' && since > 2.1) {
      if (round < ROUNDS) ask();
      else { beat = 6; game.setPhase('countdown'); }
    }
    if (phase === 'countdown') {
      const n = 5 - Math.floor(since / BEAT);
      if (n !== beat) {
        beat = n;
        if (n > 0) { game.tell('', WORDS[n]); Sound.beep(false); }
        else {
          Sound.beep(true); Sound.engine(true);
          game.setPhase('blast');
          game.tell('Blast off! Theo can count!');
          for (let i = 0; i < 90; i++) game.confetti();
        }
      }
    }
    if (phase === 'blast') {
      rise = since * since * 260;
      if (since > 3.2) { Sound.engine(false); level = Math.min(LIMITS.length - 1, level + 1); game.setPhase('done'); }
    }
  }

  function render(c, time, calm) {
    const phase = game.phase();
    const flying = phase === 'countdown' || phase === 'blast' || phase === 'done';
    if (flying) round = ROUNDS - 1; // keep a valid round for the layout
    const s = spots(), tanks = flying ? ROUNDS : round;
    Draw.moonscape(c, s.W, s.H, s.ground, false); // no Earth: it would look like one more to count
    const x = flying ? s.W / 2 : s.rocketX, size = flying ? Math.min(s.tall ? s.ground * 0.48 / 506 : 0.95, (s.ground - 90) / 506) : s.size;
    Draw.shadow(c, x, s.ground + 10, 58 * size * Math.max(0.2, 1 - rise / 900));
    c.save();
    c.translate(x + (phase === 'blast' && !calm ? (Math.random() - 0.5) * 3 : 0), s.ground + 8 - (phase === 'done' ? 0 : rise)); c.scale(size, size);
    Draw.rocket(c, { engine: 2, tanks: Array.from({ length: tanks }, (_, i) => i % 3) },
      { time, mood: 'ok', flame: phase === 'blast', squash: phase === 'right' ? Math.max(0, 1 - game.since() * 4) : 0 });
    c.restore();
    if (phase === 'countdown' && beat > 0) game.numeral(beat, game.since() % BEAT);
    if (flying) return;

    const kind = (phase === 'right' ? round - 1 : round) % THINGS.length;
    const shown = phase === 'right' ? round - 1 : round;
    if (phase === 'right') { round = shown; }
    const at = spots().at;
    if (phase === 'right') round = shown + 1;
    things.forEach((t, i) => {
      const [a, b] = at[i], bob = calm ? 0 : Math.sin(time * 2.4 + i) * 4;
      c.save(); c.translate(a, b + bob);
      if (!t.label && phase === 'counting') { const k = 1 + (calm ? 0 : Math.sin(time * 5 + i) * 0.05); c.scale(k, k); }
      if (kind === 0) Draw.star(c, s.r * 1.12, t.label ? '#ffd23f' : '#fff3b8');
      if (kind === 1) Draw.balloon(c, s.r, Draw.TANK_COLORS[i % 3]);
      if (kind === 2) Draw.mars(c, 0, 0, s.r * 0.95);
      if (t.label) label(c, t.label, s.r);
      c.restore();
    });
  }

  function label(c, n, r) {
    c.font = `800 ${r * 1.05}px "Baloo 2", system-ui, sans-serif`;
    c.textAlign = 'center'; c.textBaseline = 'middle'; c.lineJoin = 'round';
    c.lineWidth = 8; c.strokeStyle = Draw.INK; c.strokeText(n, 0, 4);
    c.fillStyle = '#fff'; c.fillText(n, 0, 4);
  }

  return { start, touch, pick, update, render };
})();
