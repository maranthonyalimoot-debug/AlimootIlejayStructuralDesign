{
  const $ = id => document.getElementById(id);
  const canvas = $('scene'), c = canvas.getContext('2d');
  const calm = matchMedia('(prefers-reduced-motion: reduce)');
  const PX_PER_M = 7;             // how tall the climb looks on screen
  const COLORS = Draw.TANK_COLORS;
  const NUMBERS = ['Zero', 'One', 'Two', 'Three', 'Four', 'Five'];
  const CHEERS = ['Hooray! Theo reached the star!', 'You did it! Great rocket!', 'Wow! Theo hugs the star!'];

  const rocket = { engine: null, tanks: [] };
  let mission = 1, phase = 'title', sim = null, alt = 0, cam = 0, time = 0, since = 0;
  let mood = 'ok', squash = 0, hop = 0, chute = 0, countdown = 3, fallFrom = 0;
  let popped = 0, wins = 0, spawnIn = 0, hintIn = 0, arrived = false;
  let floaters = [], bits = [];
  let W = 0, H = 0, area = null;  // area: the part of the scene the shelf leaves free

  // ---- Words -------------------------------------------------------------
  function tell(text, spoken = text) {
    $('caption').textContent = text;
    Sound.say(spoken);
  }

  // A child who can't read needs to see what to press, so the next part hops.
  function hint(what) {
    document.querySelectorAll('.hint').forEach(e => e.classList.remove('hint'));
    if (what === 'engine') $('engines').querySelectorAll('.part').forEach(e => e.classList.add('hint'));
    else if (what === 'bigger') $('engines').children[Math.min(2, rocket.engine + 1)].classList.add('hint');
    else if (what === 'tank') $('tanks').querySelectorAll('.part').forEach(e => e.classList.add('hint'));
    else if (what === 'launch') $('launch').classList.add('hint');
  }
  const nextHint = () => hint(rocket.engine === null ? 'engine' : rocket.tanks.length ? 'launch' : 'tank');

  function setPhase(next) {
    phase = next;
    since = 0;
    hintIn = 7;
    document.body.dataset.phase = next;
    if (next !== 'build') hint(null);
  }

  // ---- Building ----------------------------------------------------------
  function markEngine() {
    [...$('engines').children].forEach((b, i) => {
      b.classList.toggle('on', i === rocket.engine);
      b.setAttribute('aria-pressed', i === rocket.engine);
    });
  }
  function pickEngine(i) {
    if (phase !== 'build') return;
    rocket.engine = i;
    markEngine();
    hop = 1; mood = 'ok'; hintIn = 7;
    Sound.snap(i);
    tell(['Little engine!', 'Middle engine!', 'Big engine!'][i]);
    hint(rocket.tanks.length ? null : 'tank');
  }
  function addTank(color) {
    if (phase !== 'build') return;
    hintIn = 7; mood = 'ok';
    if (rocket.tanks.length >= Physics.MAX_TANKS) {
      Sound.off();
      tell("That's as tall as it goes!");
      return nextHint();
    }
    rocket.tanks.push(color);
    squash = 1;
    Sound.snap(rocket.tanks.length + 2);
    tell(NUMBERS[rocket.tanks.length] + '!');
    hint(null);
  }
  function removeTank(i) {
    rocket.tanks.splice(i, 1);
    hintIn = 7;
    Sound.off();
    tell(rocket.tanks.length ? NUMBERS[rocket.tanks.length] + '!' : 'All gone!');
    hint(null);
  }

  function launch() {
    if (phase !== 'build') return;
    if (rocket.engine === null) { tell('Theo needs an engine!'); Sound.off(); return hint('engine'); }
    if (!rocket.tanks.length) { tell('Theo needs fuel!'); Sound.off(); return hint('tank'); }
    setPhase('count');
    countdown = 4;
    mood = 'ok';
  }

  function ignite() {
    sim = Physics.create(rocket.engine, rocket.tanks.length);
    setPhase('fly');
    popped = 0; spawnIn = 1.2; floaters = [];
    Sound.engine(true);
    tell('Blast off!');
  }

  function backToPad(message, what) {
    alt = 0; chute = 0; floaters = [];
    setPhase('build');
    tell(message);
    hint(what);
    hintIn = Infinity; // keep this hint until the child acts on it
  }

  function reset() {
    rocket.engine = null;
    rocket.tanks = [];
    markEngine();
    mood = 'ok'; alt = 0; chute = 0; sim = null; bits = []; floaters = [];
    setPhase('build');
    tell('Pick an engine!', 'Theo wants to visit the star! Pick an engine!');
    hint('engine');
  }

  const MISSIONS = { 2: Moon, 3: Mars, 4: House, 5: Shapes, 6: Numbers, 7: Free }; // 7 is opened from the workshop // mission 1 lives in this file
  const tools = {
    tell, setPhase, confetti: () => confetti(),
    phase: () => phase, since: () => since, view: () => ({ W, H }),
    hintAct: on => $('act').classList.toggle('hint', on),
    burst, numeral: number, puff: (x, y) => bits.push({ x, y, vx: (Math.random() - 0.5) * 300, vy: -Math.random() * 50, g: 30, r: 8 + Math.random() * 14, life: 0.9, max: 0.9, fill: '#dfe1ee' }),
  };
  function play(which) {
    Sound.unlock();
    mission = which;
    document.body.dataset.mission = which;
    if (which === 1) return reset();
    alt = 0; sim = null; chute = 0; bits = []; floaters = [];
    Sound.engine(which === 3); // the trip to Mars starts with the engine on
    MISSIONS[which].start(tools);
  }

  // ---- Each frame --------------------------------------------------------
  function update(dt) {
    time += dt; since += dt;
    squash = Math.max(0, squash - dt * 5);
    hop = Math.max(0, hop - dt * 3);

    if (phase === 'build') {
      hintIn -= dt;
      if (hintIn <= 0) { nextHint(); hintIn = Infinity; }
    }

    if (phase === 'count') {
      const n = 3 - Math.floor(since / 0.95);
      if (n !== countdown) {
        countdown = n;
        if (n > 0) { tell('', ['', 'One', 'Two', 'Three'][n]); Sound.beep(false); }
        else { Sound.beep(true); ignite(); }
      }
    }

    if (phase === 'fly') {
      for (let left = dt; left > 0; left -= 1 / 120) Physics.step(sim, Math.min(left, 1 / 120));
      alt = sim.alt;
      if (sim.alt === 0 && sim.t > 0.8) mood = 'worried';
      else if (sim.alt > 0) mood = 'ok';
      smoke(sim.alt === 0 ? 4 : 1);
      if (sim.alt > 25) spawn(dt);
      if (since > 2 && sim.alt > 25 && since - dt <= 2) tell('Pop, pop, pop!');
      if (sim.fuel === 0) Sound.engine(false);
      if (sim.status === 'heavy') {
        Sound.engine(false); Sound.slump();
        setPhase('heavy');
        mood = 'worried';
        tell('Uh oh! Too heavy!');
      } else if (sim.status === 'empty') {
        Sound.engine(false);
        fallFrom = alt;
        setPhase('float');
        tell('Out of fuel!', 'Out of fuel! Here comes the parachute!');
      } else if (sim.status === 'star') {
        Sound.engine(false);
        arrived = false;
        setPhase('arrive');
      }
    }

    if (phase === 'heavy' && since > 2.4) backToPad('Try a bigger engine!', 'bigger');

    if (phase === 'float') {
      chute = Math.min(1, since * 2.5);
      const k = Math.min(1, Math.max(0, since - 0.8) / 4.2);
      alt = fallFrom * (1 - k * k * (3 - 2 * k));
      if (since > 5.4) {
        if (rocket.tanks.length < 3) backToPad('Add more fuel!', 'tank');
        else backToPad('Try a bigger engine!', 'bigger');
      }
    }

    if (phase === 'arrive') { // glide the last stretch up to the star
      alt += (Physics.GOAL + 60 - alt) * Math.min(1, dt * 1.7);
      if (since > 1.7 && !arrived) {
        arrived = true;
        mood = 'happy';
        Sound.fanfare();
        tell(CHEERS[wins++ % CHEERS.length]);
        for (let i = 0; i < 90; i++) confetti();
      }
      if (since > 4.2) setPhase('done');
    }
    if (phase === 'done' && Math.random() < dt * 9) confetti(true);

    if (phase !== 'title') MISSIONS[mission]?.update(dt);

    for (const f of floaters) { f.y += f.vy * dt; f.x += Math.sin(time * 2 + f.seed) * 16 * dt; }
    floaters = floaters.filter(f => f.y < H + 90);
    for (const b of bits) { b.life -= dt; b.x += b.vx * dt; b.y += b.vy * dt; b.vy += b.g * dt; }
    bits = bits.filter(b => b.life > 0);
  }

  // Bits with world: true stay put in the world as the camera climbs.
  function smoke(n) {
    if (sim.fuel === 0 || bits.length > 220) return;
    for (let i = 0; i < n; i++) {
      const onPad = alt < 12;
      bits.push({ world: true, x: (Math.random() - 0.5) * 40, y: -alt * PX_PER_M + (onPad ? 0 : 60),
        vx: (Math.random() - 0.5) * (onPad ? 520 : 70), vy: onPad ? -Math.random() * 40 : 50, g: 0,
        r: 12 + Math.random() * 20, life: 1.1, max: 1.1, fill: '#fff' });
    }
  }
  function confetti(falling) {
    const a = Math.random() * 7, v = 120 + Math.random() * 420;
    bits.push({ x: falling ? Math.random() * W : W / 2, y: falling ? -10 : H * 0.36, vx: falling ? 0 : Math.cos(a) * v, vy: falling ? 90 : Math.sin(a) * v - 160,
      g: falling ? 40 : 330, r: 7 + Math.random() * 6, life: 3, max: 3, square: true, fill: [...COLORS, '#ff8fb1', '#5fe0a0'][Math.floor(Math.random() * 5)] });
  }
  function spawn(dt) {
    spawnIn -= dt;
    if (spawnIn > 0) return;
    spawnIn = 0.75;
    const side = Math.random() < 0.5 ? -1 : 1, room = Math.max(20, W / 2 - 130);
    floaters.push({ kind: alt > Physics.GOAL * 0.45 ? 'star' : 'balloon', x: W / 2 + side * (80 + Math.random() * room), y: -60,
      vy: 120 + Math.random() * 60, seed: Math.random() * 7, color: Math.floor(Math.random() * 3), r: 36 });
  }

  const engineOn = () => ['cruise', 'quake', 'quake2', 'blast'].includes(phase) || phase === 'fly' && sim.fuel > 0;

  // ---- Layout and drawing ------------------------------------------------
  let base = 0, padY = 0, centre = 0, size = 1;
  function layout(ease) {
    const box = phase === 'build' ? $('stage').getBoundingClientRect() : { width: W, height: H };
    const finale = phase === 'arrive' || phase === 'done';
    const need = Draw.height(rocket) + (phase === 'float' ? 210 : 90);
    const target = { padY: phase === 'title' ? box.height * (W < 900 && H > W ? 0.57 : 0.68) : box.height - (phase === 'build' ? 46 : 84), centre: box.width / 2 };
    const fit = finale ? Math.min(1.35, H * 0.4 / Draw.height(rocket)) // leave room for the star
      : Math.min(1.35, (target.padY - (phase === 'title' ? box.height * 0.3 : 0)) / Math.max(need, 330));
    const k = area ? ease : 1;
    padY += (target.padY - padY) * k;
    centre += (target.centre - centre) * k;
    size += (fit - size) * k;
    area = box;
    // Hold the rocket a little below the middle of the screen once it is climbing.
    const hold = Math.min(padY, finale ? H * 0.74 : H * 0.58 + Draw.height(rocket) * size * 0.5);
    const want = Math.max(0, alt * PX_PER_M - (padY - hold));
    cam += (want - cam) * Math.min(1, k * 2.2);
    base = padY - alt * PX_PER_M + cam;
  }

  function render() {
    if (MISSIONS[mission] && phase !== 'title') {
      MISSIONS[mission].render(c, time, calm.matches);
      for (const b of bits) bit(b, 0, 0);
      return;
    }
    const climb = alt / Physics.GOAL;
    Draw.sky(c, W, H, climb);
    Draw.sun(c, W * 0.13, padY + cam - 316);
    for (let i = 0; i < 16; i++) { // clouds thin out with height
      const y = padY - 330 - i * 190 + cam * 0.8;
      if (y > -90 && y < H + 90) Draw.cloud(c, ((i * 271 + 60) % (W + 160)) - 40 + Math.sin(time * 0.2 + i) * 14, y, 0.7 + (i % 3) * 0.3, 0.95 - i * 0.03);
    }
    Draw.island(c, W, H, padY + cam, centre);

    for (const b of bits) if (b.world) bit(b, centre, padY + cam);

    // The star waits just above where the rocket stops.
    const tall = Draw.height(rocket) * size, big = Math.min(92, W * 0.2, H * 0.14);
    const starY = padY + cam - (Physics.GOAL + 60) * PX_PER_M - tall - big * (arrived && phase !== 'fly' ? 0.72 : 1.1);
    if (starY > -200) {
      c.save(); c.translate(centre, starY); c.rotate(calm.matches ? 0 : Math.sin(time * 2) * 0.08);
      Draw.circle(c, 0, 0, big * 1.5, 'rgba(255,226,110,.22)');
      Draw.star(c, big, '#ffd23f', mood === 'happy' ? 'happy' : 'smile', time);
      c.restore();
    }

    const flying = phase === 'fly' && sim.fuel > 0;
    const shake = calm.matches ? 0 : flying ? (alt === 0 ? 5 : 1.2) : 0;
    c.save();
    c.translate(centre + (Math.random() - 0.5) * shake, base - (calm.matches ? 0 : Math.sin(hop * Math.PI) * 22));
    if (phase === 'heavy') c.rotate(Math.sin(since * 9) * 0.05 * Math.max(0, 1 - since / 2));
    if (phase === 'float') c.rotate(Math.sin(since * 2.2) * 0.09 * (alt / fallFrom));
    c.scale(size, size);
    const outside = phase === 'title' || arrived && (phase === 'arrive' || phase === 'done');
    Draw.rocket(c, rocket, { time, mood: outside ? null : mood, squash, chute, flame: flying });
    c.restore();
    if (Draw.hasPhoto()) {
      if (outside && phase !== 'title') {
        c.save();
        c.translate(centre + big * 1.5, starY + big * (H < 500 ? 1.1 : 0.45) + (calm.matches ? 0 : Math.sin(time * 1.6) * 7));
        Draw.medal(c, big * 0.62);
        c.restore();
      }
    } else if (outside) { // Theo waves hello beside the pad, and floats out to meet the star
      const wave = calm.matches ? 0 : Math.sin(time * 6), k = phase === 'title' ? Math.max(0.9, size * 1.15) : big / 62;
      c.save();
      if (phase === 'title') c.translate(centre + Math.max(118, 138 * Math.min(1, size)), base + 14);
      else { c.translate(centre + big * 1.35, starY + big * (H < 500 ? 1.35 : 0.85) + (calm.matches ? 0 : Math.sin(time * 1.6) * 7)); c.rotate(0.16); }
      c.scale(k, k);
      Draw.astronaut(c, 'happy', time, wave);
      c.restore();
    }

    for (const f of floaters) {
      c.save(); c.translate(f.x, f.y);
      if (f.kind === 'star') { c.rotate(Math.sin(time * 2 + f.seed) * 0.3); Draw.star(c, f.r, '#ffe680'); } else Draw.balloon(c, f.r, COLORS[f.color]);
      c.restore();
    }
    for (const b of bits) if (!b.world) bit(b, 0, 0);

    if (phase === 'fly' || phase === 'float') progress(climb);
    if (phase === 'count' && countdown > 0) number(countdown, since % 0.95);
  }

  function bit(b, x, y) {
    c.globalAlpha = Math.min(1, b.life / b.max * 1.4);
    c.fillStyle = b.fill;
    if (b.square) { c.save(); c.translate(b.x + x, b.y + y); c.rotate(b.life * 5); c.fillRect(-b.r / 2, -b.r / 2, b.r, b.r * 0.7); c.restore(); }
    else { c.beginPath(); c.arc(b.x + x, b.y + y, b.r * (2 - b.life / b.max), 0, 7); c.fill(); }
    c.globalAlpha = 1;
  }

  // A picture of how far there is to go: the rocket climbs towards the star.
  function progress(k) {
    const top = 100, bottom = H - 40, x = 36;
    Draw.shape(c, 'rgba(255,255,255,.35)', p => p.roundRect(x - 8, top, 16, bottom - top, 8), 0);
    const y = bottom - (bottom - top - 26) * Math.min(1, k);
    Draw.shape(c, '#ff8fb1', p => p.roundRect(x - 8, y, 16, bottom - y, 8), 0);
    c.save(); c.translate(x, top); Draw.star(c, 24, '#ffd23f'); c.restore();
    c.save(); c.translate(x, y + 14); c.scale(0.2, 0.2); Draw.rocket(c, { engine: rocket.engine, tanks: [] }, { time: 1, mood: 'ok' }); c.restore();
  }

  function number(n, age) {
    const k = calm.matches ? 1 : 1 + 0.5 * Math.max(0, 1 - age * 5);
    c.save();
    c.translate(W > H ? W * 0.24 : W / 2, H * (W > H ? 0.45 : 0.27)); c.scale(k, k); // beside the rocket when there is no room above
    c.font = `800 ${Math.min(230, H * 0.32)}px "Baloo 2", system-ui, sans-serif`;
    c.textAlign = 'center'; c.textBaseline = 'middle'; c.lineJoin = 'round';
    c.lineWidth = 26; c.strokeStyle = Draw.INK; c.strokeText(n, 0, 0);
    c.fillStyle = COLORS[(6 - n) % 3]; c.fillText(n, 0, 0);
    c.restore();
  }

  function resize() {
    const d = Math.min(2, devicePixelRatio || 1);
    W = innerWidth; H = innerHeight;
    canvas.width = Math.round(W * d); canvas.height = Math.round(H * d);
    c.setTransform(d, 0, 0, d, 0, 0);
    area = null;
  }

  // ---- Input -------------------------------------------------------------
  // Parts respond as soon as a finger lands: small hands press, drag and linger.
  // Keyboard presses arrive as clicks with detail 0.
  function press(button, action) {
    button.addEventListener('pointerdown', e => { if (e.button === 0) { Sound.unlock(); action(e); } });
    button.addEventListener('click', e => { if (e.detail === 0) { Sound.unlock(); action(e); } });
  }
  function part(row, label, draw, action) {
    const b = document.createElement('button'), icon = document.createElement('canvas');
    b.type = 'button'; b.className = 'part'; b.setAttribute('aria-label', label);
    icon.width = 260; icon.height = 180;
    const g = icon.getContext('2d');
    g.translate(130, 0);
    draw(g);
    icon.style.objectFit = 'contain';
    b.append(icon); $(row).append(b);
    press(b, action);
  }
  ['Little engine', 'Middle engine', 'Big engine'].forEach((label, i) => part('engines', label, g => {
    g.translate(0, [66, 68, 70][i]); g.scale([1.35, 1.15, 1.12][i], [1.35, 1.15, 1.12][i]); Draw.flame(g, i, 0); Draw.engine(g, i);
  }, () => pickEngine(i)));
  ['Red fuel tank', 'Yellow fuel tank', 'Blue fuel tank'].forEach((label, i) => part('tanks', label, g => {
    g.translate(0, 152); g.scale(2.3, 2.3); Draw.tank(g, i);
  }, () => addTank(i)));
  press($('launch'), launch);
  // These two wait for the finger to lift, because iOS only allows sound after a full tap.
  $('play').addEventListener('click', () => play(1));
  $('playmoon').addEventListener('click', () => play(2));
  $('playmars').addEventListener('click', () => play(3));
  $('playhouse').addEventListener('click', () => play(4));
  $('playshapes').addEventListener('click', () => play(5));
  for (const kind of ['square', 'rectangle', 'triangle', 'circle']) press($('shape-' + kind), e => MISSIONS[mission].pick(kind, e));
  for (const [id, plan] of Object.entries(Shapes.PLANS)) {
    const b = document.createElement('button'), icon = document.createElement('canvas'), g = icon.getContext('2d');
    b.type = 'button'; b.className = 'tile'; b.id = 'plan-' + id; b.setAttribute('aria-label', 'Build ' + plan.name);
    icon.width = icon.height = 300;
    g.translate(150, 282); g.scale(0.95, 0.95);
    Draw.thing(g, plan, { built: plan.pieces.length, time: 1, done: true, window: false });
    b.append(icon); $('plans').append(b);
    press(b, () => Shapes.choose(id));
  }
  press($('shape-brace'), () => House.brace());
  canvas.addEventListener('pointerdown', () => { if (mission === 4) House.brace(); }); // tapping the house works too
  $('again').addEventListener('click', () => play(mission));
  $('next').addEventListener('click', () => play(mission % 6 + 1));

  { // The last workshop tile opens free building.
    const b = document.createElement('button'), icon = document.createElement('canvas'), g = icon.getContext('2d');
    b.type = 'button'; b.className = 'tile'; b.id = 'plan-free'; b.setAttribute('aria-label', 'Build anything');
    icon.width = icon.height = 300;
    for (const [kind, x, y, w, h, color, turn] of [['square', 92, 200, 92, 92, '#3f8cff', -0.2], ['triangle', 205, 100, 104, 90, '#ff5a4d', 0.25], ['circle', 92, 88, 88, 88, '#ffc928', 0], ['rectangle', 205, 212, 118, 54, '#35bf6b', -0.35]]) {
      g.save(); g.translate(x, y); g.rotate(turn); Draw.piece(g, kind, w, h, color); g.restore();
    }
    b.append(icon); $('plans').append(b);
    press(b, () => play(7));
  }
  press($('bin'), () => Free.clear());
  press($('show'), () => Free.show());
  canvas.addEventListener('pointerdown', e => {
    if (mission === 7) Free.grab(e);
    if (mission === 6) Numbers.touch(e.clientX, e.clientY);
  });
  addEventListener('pointermove', e => { if (mission === 7) Free.drag(e); });
  for (const type of ['pointerup', 'pointercancel']) addEventListener(type, e => { if (mission === 7) Free.drop(e); });

  $('playnumbers').addEventListener('click', () => play(6));
  [...$('numbers').children].forEach((b, i) => press(b, () => Numbers.pick(i)));

  $('home').addEventListener('click', () => {
    Sound.unlock(); Sound.engine(false); window.speechSynthesis?.cancel();
    mission = 1; document.body.dataset.mission = 1;
    rocket.engine = null; rocket.tanks = []; markEngine();
    alt = 0; chute = 0; sim = null; arrived = false; mood = 'ok'; bits = []; floaters = [];
    fingers.clear();
    $('caption').textContent = '';
    setPhase('title');
  });

  // Mission 3: the rocket goes wherever a finger is.
  for (const type of ['pointerdown', 'pointermove']) canvas.addEventListener(type, e => {
    if (mission === 3 && (e.buttons || e.pointerType === 'touch')) Mars.steer(e.clientX);
  });
  addEventListener('keydown', e => {
    if (mission === 3 && phase === 'cruise' && (e.key === 'ArrowLeft' || e.key === 'ArrowRight')) { e.preventDefault(); Mars.nudge(e.key === 'ArrowLeft' ? -1 : 1); }
  });

  // Mission 2 has one control, held down. Track every finger, so a resting palm
  // or a second hand doesn't cut the engine.
  const fingers = new Set();
  const holding = () => { if (mission === 2 && phase !== 'title') Moon.press(fingers.size > 0); };
  const letGo = id => { if (fingers.delete(id)) holding(); };
  for (const e of [$('act'), canvas]) e.addEventListener('pointerdown', ev => { Sound.unlock(); fingers.add(ev.pointerId); holding(); });
  for (const type of ['pointerup', 'pointercancel']) addEventListener(type, ev => letGo(ev.pointerId));
  addEventListener('keydown', ev => {
    if (mission !== 2 || !['descend', 'walk'].includes(phase) || ev.repeat || ![' ', 'Enter'].includes(ev.key) || ev.target === $('mute')) return;
    ev.preventDefault(); Sound.unlock(); fingers.add('key'); holding();
  });
  addEventListener('keyup', ev => { if ([' ', 'Enter'].includes(ev.key)) letGo('key'); });
  addEventListener('blur', () => { fingers.clear(); holding(); });
  $('mute').addEventListener('click', () => {
    const on = $('mute').getAttribute('aria-pressed') !== 'true';
    $('mute').setAttribute('aria-pressed', on);
    Sound.set(on);
    if (on && engineOn()) Sound.engine(true);
  });

  function pop(f) {
    floaters.splice(floaters.indexOf(f), 1);
    Sound.pop(popped++);
    burst(f.x, f.y, f.kind === 'star' ? '#ffe680' : COLORS[f.color]);
  }
  function burst(x, y, fill) {
    for (let i = 0; i < 12; i++) {
      const a = i / 12 * 6.28;
      bits.push({ x, y, vx: Math.cos(a) * 190, vy: Math.sin(a) * 190, g: 120, r: 9, life: 0.6, max: 0.6, fill });
    }
  }
  canvas.addEventListener('pointerdown', e => {
    Sound.unlock();
    const near = floaters.map(f => [Math.hypot(f.x - e.clientX, f.y - e.clientY), f]).sort((a, b) => a[0] - b[0])[0];
    if (near && near[0] < near[1].r + 30) return pop(near[1]); // generous target
    if (phase !== 'build' || Math.abs(e.clientX - centre) > 60 * size) return;
    const up = (base - e.clientY) / size - (rocket.engine === null ? 42 : Draw.ENGINE_H[rocket.engine]);
    const i = Math.floor(up / Draw.TANK_H);
    if (i >= 0 && i < rocket.tanks.length) removeTank(i);
    else if (i >= rocket.tanks.length && up < rocket.tanks.length * Draw.TANK_H + 180) { hop = 1; Sound.giggle(); }
  });
  addEventListener('keydown', e => {
    if (e.key === ' ' && phase === 'fly' && floaters.length) { e.preventDefault(); pop(floaters[0]); }
  });
  for (const type of ['contextmenu', 'gesturestart', 'dblclick']) document.addEventListener(type, e => e.preventDefault());
  document.addEventListener('touchmove', e => e.preventDefault(), { passive: false });
  document.addEventListener('visibilitychange', () => {
    if (document.hidden) Sound.engine(false);
    else if (engineOn()) Sound.engine(true);
  });

  addEventListener('resize', resize);
  resize();
  let before = performance.now();
  requestAnimationFrame(function frame(now) {
    const dt = Math.min(0.05, Math.max(0, (now - before) / 1000)); // hidden tabs pause the game
    before = now;
    update(dt);
    layout(Math.min(1, dt * 6));
    render();
    requestAnimationFrame(frame);
  });
}
