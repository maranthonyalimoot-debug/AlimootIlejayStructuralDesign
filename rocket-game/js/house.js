// Mission 4: build a Moon house from shapes, then brace it against a moonquake.
// Square frames lean when the ground shakes. Braces turn them into triangles,
// which hold their shape. The roof is already a triangle, so it never bends.
// `game` is the set of shared helpers that game.js passes in.
const House = (() => {
  const FLOOR = Draw.FLOOR; // height of one storey
  const SLOTS = [
    { shape: 'square', y: FLOOR * 0.5, ask: 'Find the square!' },
    { shape: 'square', y: FLOOR * 1.5, ask: 'One more square!' },
    { shape: 'triangle', y: FLOOR * 2 + 40, ask: 'Find the triangle!' },
    { shape: 'circle', y: FLOOR * 1.5, ask: 'Find the circle!' },
  ];
  const FLIGHT = 0.45, SHAKE = 3.2; // seconds
  let game, built, flying, wrong, braces, idle, squash;

  const button = shape => document.getElementById('shape-' + shape);
  function hint(shape) {
    for (const s of ['square', 'triangle', 'circle', 'brace']) button(s).classList.toggle('hint', s === shape);
  }

  function start(g) {
    game = g;
    built = 0; flying = null; wrong = 0; braces = 0; idle = 0; squash = 0;
    hint(null);
    game.setPhase('shapes');
    game.tell(SLOTS[0].ask, "Let's build Theo a Moon house! Find the square!");
  }

  function pick(shape) {
    if (game.phase() !== 'shapes' || flying || built >= SLOTS.length) return;
    idle = 0;
    const want = SLOTS[built].shape;
    if (shape !== want) {
      Sound.off();
      game.tell(`That's a ${shape}!`, `That's a ${shape}! Can you find the ${want}?`);
      if (++wrong >= 2) hint(want);
      return;
    }
    const box = button(shape).getBoundingClientRect();
    flying = { shape, t: 0, x: box.x + box.width / 2, y: box.y + box.height / 2 };
    wrong = 0;
    hint(null);
  }

  function brace() {
    if (game.phase() !== 'brace' || braces >= 2) return;
    braces++; squash = 1; idle = 0;
    Sound.snap(braces * 3);
    hint(null);
    game.tell(braces === 1 ? 'One! One more!' : 'Two! Strong triangles!');
    if (braces === 2) game.setPhase('ready');
  }

  function quake(phase) {
    game.setPhase(phase);
    Sound.engine(true);
    game.tell('Moonquake!', phase === 'quake' ? 'Uh oh! A moonquake!' : 'Here comes another moonquake!');
  }

  function update(dt) {
    const phase = game.phase(), since = game.since();
    squash = Math.max(0, squash - dt * 4);
    idle += dt;
    if (phase === 'shapes') {
      if (flying && (flying.t += dt / FLIGHT) >= 1) {
        flying = null;
        built++; squash = 1; idle = 0;
        Sound.snap(built);
        const next = SLOTS[built];
        if (next) game.tell(next.ask);
        else { game.tell('A house for Theo!'); Sound.giggle(); game.setPhase('admire'); }
      }
      if (idle > 8 && !flying && built < SLOTS.length) { idle = 0; hint(SLOTS[built].shape); game.tell(SLOTS[built].ask); }
    }
    if (phase === 'admire' && since > 2) quake('quake');
    if (phase === 'quake' && since > SHAKE) {
      Sound.engine(false);
      idle = 0;
      game.setPhase('brace');
      game.tell('Make it strong!', 'So wobbly! Tap to make it strong!');
      hint('brace');
    }
    if (phase === 'brace' && idle > 8) { idle = 0; game.tell('Make it strong!'); hint('brace'); }
    if (phase === 'ready' && since > 2) quake('quake2');
    if (phase === 'quake2' && since > SHAKE) {
      Sound.engine(false); Sound.fanfare();
      game.setPhase('home');
      game.tell('Hooray! A strong house!', 'Hooray! Theo built a strong house!');
      for (let i = 0; i < 90; i++) game.confetti();
    }
    if (phase === 'home' && since > 3) game.setPhase('done');
  }

  // How far the two storeys lean, as slopes. A brace fixes only its own storey.
  function lean(calm) {
    const phase = game.phase(), t = game.since();
    let slope = 0;
    if (phase === 'quake') slope = Math.sin(t * (calm ? 2 : 6)) * 0.3 * Math.min(1, t * 2);
    if (phase === 'brace') return [braces ? 0 : 0.14, 0.14]; // left crooked until it is braced
    if (phase === 'quake2') slope = Math.sin(t * (calm ? 2 : 13)) * 0.008;
    return [slope, slope];
  }

  function render(c, time, calm) {
    const { W, H } = game.view(), tall = H > W, low = !tall && H < 500;
    const ground = H - (low ? 56 : tall ? 200 : 190);
    const size = Math.min(1.2, (ground - (low ? 66 : 100)) / (FLOOR * 2 + 90), W / 330);
    const phase = game.phase(), shaking = phase === 'quake' || phase === 'quake2';
    const cx = tall ? W * 0.4 : W * 0.42, inside = phase === 'home' || phase === 'done';

    c.save();
    if (shaking && !calm) c.translate((Math.random() - 0.5) * 7, (Math.random() - 0.5) * 4);
    Draw.moonscape(c, W, H, ground);
    Draw.shadow(c, cx, ground + 9, 92 * size);
    c.save();
    c.translate(cx, ground + 6); c.scale(size, size);
    Draw.house(c, { built, braces, squash, lean: lean(calm), lit: inside, time,
      next: phase === 'shapes' && !flying ? built : -1, slots: SLOTS });
    c.restore();
    if (!inside) {
      const hop = phase === 'ready' || phase === 'admire' ? Math.abs(Math.sin(time * 4)) * 22 : 0;
      const x = cx + 118 * size, k = size * 0.95;
      Draw.shadow(c, x, ground + 14, 32 * k);
      c.save(); c.translate(x, ground + 14 - (calm ? 0 : hop * k)); c.scale(k, k);
      Draw.astronaut(c, phase === 'quake' || phase === 'brace' ? 'worried' : hop ? 'happy' : 'ok', time, calm ? 0 : Math.sin(time * 6));
      c.restore();
    }
    if (flying) {
      const t = flying.t, slot = SLOTS[built], ty = ground + 6 - slot.y * size;
      c.save();
      c.translate(flying.x + (cx - flying.x) * t, flying.y + (ty - flying.y) * t - Math.sin(t * Math.PI) * 60);
      c.scale(size * (0.55 + 0.45 * t), size * (0.55 + 0.45 * t));
      Draw.block(c, slot.shape);
      c.restore();
    }
    c.restore();
  }

  return { start, pick, brace, update, render };
})();
