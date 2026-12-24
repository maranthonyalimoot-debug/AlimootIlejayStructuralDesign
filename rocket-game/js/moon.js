// Mission 2: land on the Moon, then jump for stars.
// `game` is the set of shared helpers that game.js passes in.
const Moon = (() => {
  const STARS = 3, JUMP = 1.7; // seconds in the air: things fall slowly on the Moon
  let game, ship, held, warned, caught, jump, theoX, fromX, starX, flag, idle;

  function start(g) {
    game = g;
    ship = Physics.createLander();
    held = warned = false;
    caught = 0; jump = -1; flag = 0; theoX = fromX = 0; starX = -26; idle = 0;
    game.setPhase('descend');
    game.tell('Hold to slow down!', 'Here comes the Moon! Hold the button to slow down!');
    game.hintAct(true);
  }

  // The button, or a finger anywhere on the scene.
  function press(down) {
    const phase = game.phase();
    if (phase === 'descend' && down !== held) {
      held = down;
      Sound.engine(down);
      if (down) game.hintAct(false);
    } else if (phase !== 'descend') held = false;
    if (phase === 'walk' && down && jump < 0 && caught < STARS) {
      jump = 0; fromX = theoX; idle = 0;
      game.hintAct(false);
      Sound.boing();
    }
  }

  function update(dt) {
    const phase = game.phase(), { W } = game.view();
    if (phase === 'descend') {
      const event = Physics.stepLander(ship, held, dt);
      if (!warned && !held && ship.alt < 34 && ship.v < -Physics.SAFE_SPEED) {
        warned = true;
        game.tell('Slow down!');
        game.hintAct(true);
      }
      if (event === 'bounce') {
        warned = false;
        Sound.boing();
        dust(14);
        game.tell('Boing! Hold the button!');
        game.hintAct(true);
      } else if (event === 'landed') {
        held = false;
        Sound.engine(false); Sound.fanfare();
        dust(26);
        game.setPhase('landed');
        game.tell('Touchdown!', 'Touchdown! Theo is on the Moon!');
      }
      if (held && ship.alt < 14) dust(1);
    }
    if (phase === 'landed' && game.since() > 2.4) {
      game.setPhase('walk');
      game.tell('Jump!', 'Jump and catch the stars!');
      game.hintAct(true);
    }
    if (phase === 'walk') {
      idle += dt;
      if (idle > 7 && jump < 0 && caught < STARS) { idle = 0; game.tell('Jump!'); game.hintAct(true); }
      if (jump >= 0) {
        const before = jump;
        jump += dt / JUMP;
        theoX = fromX + (starX - fromX) * Math.min(1, jump * 2);
        if (before < 0.45 && jump >= 0.45) {
          caught++;
          const s = spots();
          game.burst(s.theo + starX * s.size, s.starY, '#ffe680');
          Sound.pop(caught * 2);
          game.tell(['One!', 'Two!', 'Three!'][caught - 1]);
        }
        if (jump >= 1) {
          jump = -1;
          starX = -starX; // the next star is on the other side
          if (caught === STARS) {
            game.setPhase('flag');
            Sound.fanfare();
            game.tell('Hooray! Theo landed on the Moon!');
            for (let i = 0; i < 90; i++) game.confetti();
          }
        }
      }
    }
    if (phase === 'flag') {
      flag = Math.min(1, flag + dt * 2.5);
      if (game.since() > 2.6) game.setPhase('done');
    }
  }

  function spots() {
    const { W, H } = game.view(), tall = H > W, low = !tall && H < 500; // low: buttons sit beside, not below
    const ground = H - (tall ? 210 : Math.min(150, H * 0.24));
    const size = Math.min(1.1, (ground - 60) / 400, W / 390);
    const walking = !['descend', 'landed'].includes(game.phase());
    return { W, H, ground, size, walking,
      ship: W / 2 - (walking ? (low ? W * 0.3 : Math.min(W * 0.2, 170)) : 0),
      theo: W / 2 + (low ? -W * 0.06 : Math.min(W * 0.15, 150)),
      starY: ground - 235 * size,
      pxPerM: (ground - 70 - Draw.LANDER_H * size) / Physics.LANDER_START };
  }

  function dust(n) {
    const s = spots();
    for (let i = 0; i < n; i++) game.puff(s.ship + (Math.random() - 0.5) * 90 * s.size, s.ground);
  }

  let shipX = null;
  function render(c, time, calm) {
    const s = spots();
    shipX = shipX === null || !s.walking ? s.ship : shipX + (s.ship - shipX) * 0.08; // make room for Theo
    Draw.moonscape(c, s.W, s.H, s.ground);
    const y = s.ground - ship.alt * s.pxPerM, high = ship.alt / Physics.LANDER_START;
    Draw.shadow(c, shipX, s.ground + 5, 92 * s.size * (1 - high * 0.5));
    c.save();
    c.translate(shipX + (held && !calm ? (Math.random() - 0.5) * 2 : 0), y);
    c.scale(s.size, s.size);
    const fast = ship.v < -Physics.SAFE_SPEED && !held && ship.alt < 34;
    Draw.lander(c, { time, burning: held, empty: s.walking, mood: fast ? 'worried' : 'ok' });
    c.restore();
    if (!s.walking) return;

    if (flag) { c.save(); c.translate(s.theo + theoX * s.size + 46 * s.size, s.ground + 8); c.scale(s.size, s.size * flag); Draw.flag(c); c.restore(); }
    if (caught < STARS && jump < 0.45 && game.phase() === 'walk') {
      c.save(); c.translate(s.theo + starX * s.size, s.starY);
      if (!calm) c.rotate(Math.sin(time * 2) * 0.2);
      Draw.star(c, 30 * s.size, '#ffd23f', 'smile', time);
      c.restore();
    }
    const up = jump < 0 ? 0 : 4 * jump * (1 - jump) * 125 * s.size, x = s.theo + theoX * s.size;
    Draw.shadow(c, x, s.ground + 12, 34 * s.size * (1 - up / 300));
    c.save(); c.translate(x, s.ground + 12 - up); c.scale(s.size, s.size);
    Draw.astronaut(c, up || flag ? 'happy' : 'ok', time, calm ? 0 : Math.sin(time * 6));
    c.restore();
    for (let i = 0; i < caught; i++) { // stars caught so far, for counting
      c.save(); c.translate(s.W / 2 + (i - 1) * 46, 134); Draw.star(c, 19, '#ffd23f'); c.restore();
    }
  }

  return { start, press, update, render };
})();
