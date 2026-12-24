// Mission 3: steer to Mars, catching fuel and going around space rocks.
// `game` is the set of shared helpers that game.js passes in.
const Mars = (() => {
  const NEEDED = 5;
  const ORDER = ['fuel', 'fuel', 'rock', 'fuel', 'rock']; // repeats until there is enough fuel
  const NUMBERS = ['One!', 'Two!', 'Three!', 'Four!', 'Five!'];
  let game, ship, things, caught, turn, nextIn, missed, steered, travelled, idle;

  function start(g) {
    game = g;
    ship = { x: 0, target: 0, tilt: 0, wobble: 0 }; // x is measured from the middle
    things = []; caught = []; turn = 0; nextIn = 1.6; missed = 0; travelled = 0; idle = 0;
    steered = false;
    game.setPhase('cruise');
    game.tell('Slide to steer!', "Let's fly to Mars! Slide your finger to steer. Catch the fuel!");
  }

  function spots() {
    const { W, H } = game.view();
    const size = Math.min(0.8, Math.max(0.4, H * 0.2 / 274));
    return { W, H, size, base: H * 0.88, reach: Math.min(300, W / 2 - 48), mid: W / 2, tall: H > W };
  }

  function steer(x) {
    if (game.phase() !== 'cruise') return;
    const s = spots();
    ship.target = Math.max(-s.reach, Math.min(s.reach, x - s.mid));
    steered = true; idle = 0;
  }
  const nudge = way => steer(spots().mid + ship.target + way * 70); // arrow keys

  function add(s) {
    const kind = ORDER[turn++ % ORDER.length];
    let x = (Math.random() * 2 - 1) * s.reach;
    // After two misses the next tank comes straight to the rocket, so nobody gets stuck.
    if (kind === 'fuel' && missed >= 2) x = ship.x;
    // Leave a clear way around every rock.
    const last = things[things.length - 1];
    if (last && Math.abs(last.x - x) < 90) x += x > 0 ? -130 : 130;
    x = Math.max(-s.reach, Math.min(s.reach, x));
    things.push({ kind, x, y: -60, vx: 0, spin: Math.random() * 6, color: turn % 3, hit: false });
  }

  function update(dt) {
    const s = spots(), phase = game.phase();
    travelled += dt;
    ship.wobble = Math.max(0, ship.wobble - dt);
    if (phase === 'cruise') {
      const before = ship.x;
      ship.x += (ship.target - ship.x) * Math.min(1, dt * 7);
      const lean = Math.max(-0.4, Math.min(0.4, (ship.x - before) / Math.max(dt, 0.001) * 0.0011));
      ship.tilt += (lean - ship.tilt) * Math.min(1, dt * 9);

      idle += dt;
      if (idle > 9) { idle = 0; steered = false; game.tell('Slide to steer!'); }
      nextIn -= dt;
      if (nextIn <= 0) { add(s); nextIn = 1.45; }

      const top = s.base - 274 * s.size;
      for (const t of things) {
        t.y += Math.max(120, s.H * 0.23) * dt;
        t.x += t.vx * dt;
        const dx = Math.abs(t.x - ship.x), level = t.y > top - 24 && t.y < s.base;
        if (t.hit || !level) continue;
        if (t.kind === 'fuel' && dx < 66 * s.size + 34) { // easy to catch
          t.hit = true; missed = 0;
          caught.push(t.color);
          Sound.pop(caught.length + 1);
          game.burst(s.mid + t.x, t.y, Draw.TANK_COLORS[t.color]);
          game.tell(NUMBERS[caught.length - 1]);
        } else if (t.kind === 'rock' && dx < 42 * s.size + 18) { // harder to bump
          t.hit = true; t.vx = (t.x < ship.x ? -1 : 1) * 260;
          ship.wobble = 1;
          Sound.boing();
          game.tell('Bonk! Go around!');
        }
      }
      things = things.filter(t => {
        if (t.kind === 'fuel' && t.hit) return false;
        if (t.y < s.H + 70) return true;
        if (t.kind === 'fuel') missed++;
        return false;
      });
      if (caught.length >= NEEDED) {
        things = [];
        game.setPhase('orbit');
        Sound.engine(false);
        Sound.fanfare();
        game.tell('Hooray! Theo flew to Mars!');
        for (let i = 0; i < 90; i++) game.confetti();
      }
    }
    if (phase === 'orbit' && game.since() > 4) game.setPhase('done');
  }

  function render(c, time, calm) {
    const s = spots(), cruising = game.phase() === 'cruise';
    Draw.space(c, s.W, s.H, calm ? 0 : travelled * (cruising ? 1 : 0.15));

    // Mars grows with every tank caught, then fills the sky.
    const k = cruising ? 0 : game.phase() === 'done' ? 1 : Math.min(1, game.since() / 1.4), ease = k * k * (3 - 2 * k);
    const far = 16 + caught.length * 6, near = Math.min(s.W * 0.25, s.H * 0.2);
    const r = far + (near - far) * ease, mx = s.mid, my = (s.tall ? 172 : 128) + (s.H * (s.tall ? 0.37 : 0.5) - (s.tall ? 172 : 128)) * ease;

    if (cruising) {
      Draw.mars(c, mx, my, r);
      for (const t of things) {
        c.save(); c.translate(s.mid + t.x, t.y);
        if (t.kind === 'rock') { c.rotate(calm ? 0 : t.spin + time * 0.7); Draw.rock(c, 38); }
        else { c.rotate(calm ? 0 : Math.sin(time * 2 + t.spin) * 0.18); c.translate(0, 24); c.scale(0.92, 0.92); Draw.tank(c, t.color); }
        c.restore();
      }
      rocket(c, s.mid + ship.x, s.base, s.size, ship.tilt + (calm ? 0 : Math.sin(time * 22) * 0.16 * ship.wobble), time, true);
      if (!steered) for (const way of [-1, 1]) {
        c.save(); c.translate(s.mid + ship.x + way * (92 + (calm ? 0 : Math.sin(time * 5) * 9)), s.base - 90 * s.size); c.scale(way, 1);
        Draw.arrow(c); c.restore();
      }
      for (let i = 0; i < NEEDED; i++) { // empty places to fill, for counting
        c.save(); c.translate(s.mid + (i - 2) * 46, s.tall ? 122 : 84); c.scale(0.46, 0.46);
        if (i < caught.length) Draw.tank(c, caught[i]); else Draw.slot(c);
        c.restore();
      }
      return;
    }

    // Round and round: behind the planet for half of each lap, in front for the rest.
    const a = Math.PI / 2 + (calm ? 0 : Math.max(0, travelledIn()) * 1.5);
    const ox = mx + Math.cos(a) * near * 1.62, oy = my + Math.sin(a) * near * 0.6;
    const x = s.mid + ship.x + (ox - s.mid - ship.x) * ease, y = s.base + (oy - s.base) * ease;
    const heading = Math.atan2(Math.cos(a) * 0.6, -Math.sin(a) * 1.62) + Math.PI / 2;
    const small = s.size + (Math.max(0.24, near / 330) - s.size) * ease;
    const turnBy = heading > Math.PI ? heading - Math.PI * 2 : heading;
    const fly = () => rocket(c, x, y, small, turnBy * ease, time, k < 1);
    if (Math.sin(a) < 0) { fly(); Draw.mars(c, mx, my, r); } else { Draw.mars(c, mx, my, r); fly(); }

    if (k < 1) return;
    c.save();
    c.translate(s.tall ? s.mid : s.W * 0.16, s.tall ? s.H * 0.66 : s.H * 0.62);
    const badge = Math.min(48, s.H * 0.12);
    if (Draw.hasPhoto()) Draw.medal(c, badge);
    else { c.translate(0, badge); c.scale(badge / 60, badge / 60); Draw.astronaut(c, 'happy', time, calm ? 0 : Math.sin(time * 6)); }
    c.restore();
  }

  let orbitFrom = 0;
  function travelledIn() { // seconds since the orbit began, across the change to 'done'
    if (game.phase() === 'orbit') orbitFrom = travelled - game.since();
    return travelled - orbitFrom;
  }

  function rocket(c, x, y, size, tilt, time, burning) {
    c.save();
    const half = 137 * size;
    c.translate(x, y - half); c.rotate(tilt); c.translate(0, half); c.scale(size, size);
    Draw.rocket(c, { engine: 1, tanks: [2] }, { time, mood: ship.wobble > 0.2 ? 'worried' : 'ok', flame: burning });
    c.restore();
  }

  return { start, update, render, steer, nudge };
})();
