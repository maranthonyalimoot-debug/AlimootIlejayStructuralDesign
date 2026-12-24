// Mission 5, the shape workshop: choose something to build, then find its shapes.
// `game` is the set of shared helpers that game.js passes in.
const Shapes = (() => {
  // Each piece is [shape, x, y, width, height, colour, turn], measured from the ground at
  // the middle, with y going up. Pieces are listed in the order they are asked for,
  // which is also back to front. To add something new to build, add it here.
  // `photo` is the piece that becomes Theo's window; `trick` is what it does when finished.
  const RED = '#ff5a4d', BLUE = '#3f8cff', GOLD = '#ffc928', WHITE = '#fbfcff', GREEN = '#35bf6b', ORANGE = '#ff8a3d', PURPLE = '#a56bf0', GREY = '#c7d0e4';
  const SKY = '#8fb4ea', PINK = '#ff9fc0', LEFT = -Math.PI / 2;
  const PLANS = {
    rocket: { name: 'a rocket', cheer: 'Whoosh! What a rocket!', trick: 'fly', photo: 5, pieces: [
      ['rectangle', 0, 120, 92, 150, WHITE], ['triangle', 0, 232, 92, 74, RED], ['square', 0, 23, 46, 46, GREY],
      ['triangle', -72, 77, 50, 64, BLUE], ['triangle', 72, 77, 50, 64, BLUE], ['circle', 0, 145, 56, 56, GOLD]] },
    dinosaur: { name: 'a dinosaur', cheer: 'Roar! What a dinosaur!', trick: 'stomp', eyes: true, mouth: [100, 212, 9], pieces: [
      ['rectangle', -30, 30, 32, 60, GREEN], ['rectangle', 38, 30, 32, 60, GREEN], ['triangle', -88, 88, 58, 74, GREEN, LEFT],
      ['triangle', -28, 137, 38, 32, GOLD], ['triangle', 14, 137, 38, 32, GOLD], ['rectangle', 4, 90, 124, 66, GREEN],
      ['rectangle', 62, 152, 36, 118, GREEN], ['square', 80, 220, 66, 66, GREEN], ['circle', 88, 230, 24, 24, WHITE]] },
    train: { name: 'a train', cheer: 'Choo choo! What a train!', trick: 'drive', photo: 4, pieces: [
      ['square', -66, 100, 92, 92, BLUE], ['triangle', -66, 166, 116, 40, GOLD], ['rectangle', 72, 140, 28, 56, GREY],
      ['rectangle', 44, 86, 128, 62, RED], ['circle', -66, 106, 52, 52, WHITE], ['circle', -72, 30, 60, 60, PURPLE], ['circle', 6, 30, 60, 60, PURPLE], ['circle', 76, 30, 60, 60, PURPLE]] },
    cat: { name: 'a cat', cheer: 'Meow! What a cat!', trick: 'dance', eyes: true, mouth: [0, 142, 9], pieces: [
      ['rectangle', 72, 58, 24, 96, ORANGE, 0.45], ['square', 0, 54, 108, 108, ORANGE], ['triangle', -38, 212, 50, 54, ORANGE], ['triangle', 38, 212, 50, 54, ORANGE],
      ['circle', 0, 160, 124, 124, ORANGE], ['circle', -24, 172, 28, 28, WHITE], ['circle', 24, 172, 28, 28, WHITE], ['triangle', 0, 151, 20, 15, PINK, Math.PI]] },
    rover: { name: 'a Moon car', cheer: 'Beep beep! What a Moon car!', trick: 'drive', pieces: [
      ['rectangle', 0, 74, 220, 62, ORANGE], ['square', -34, 142, 74, 74, BLUE], ['triangle', 62, 127, 74, 44, GOLD],
      ['circle', -64, 34, 68, 68, GREY], ['circle', 64, 34, 68, 68, GREY]] },
    elephant: { name: 'an elephant', cheer: 'Toot toot! What an elephant!', trick: 'stomp', eyes: true, pieces: [
      ['rectangle', -80, 36, 42, 72, SKY], ['rectangle', 20, 36, 42, 72, SKY], ['rectangle', -28, 122, 152, 108, SKY],
      ['rectangle', 106, 88, 30, 104, SKY], ['square', 76, 164, 92, 92, SKY], ['circle', 40, 164, 72, 72, PINK], ['circle', 94, 178, 24, 24, WHITE]] },
    robot: { name: 'a robot', cheer: 'Beep boop! What a robot!', trick: 'dance', eyes: true, mouth: [0, 190, 13], pieces: [
      ['rectangle', -28, 30, 32, 60, GREY], ['rectangle', 28, 30, 32, 60, GREY], ['square', 0, 112, 106, 106, GREEN],
      ['square', 0, 204, 78, 78, PURPLE], ['triangle', 0, 265, 58, 44, RED], ['circle', -18, 210, 26, 26, WHITE], ['circle', 18, 210, 26, 26, WHITE]] },
    castle: { name: 'a castle', cheer: 'Hooray! What a castle!', trick: 'bounce', photo: 5, pieces: [
      ['square', 0, 58, 116, 116, GOLD], ['rectangle', -84, 80, 62, 160, PURPLE], ['rectangle', 84, 80, 62, 160, PURPLE],
      ['triangle', -84, 190, 84, 60, RED], ['triangle', 84, 190, 84, 60, RED], ['circle', 0, 66, 56, 56, WHITE]] },
  };
  const KINDS = ['square', 'rectangle', 'triangle', 'circle'];
  const FLIGHT = 0.45, SHOW = 3.6; // seconds
  let game, id, plan, built, flying, wrong, idle, squash;

  const button = shape => document.getElementById('shape-' + shape);
  const hint = shape => KINDS.forEach(k => button(k).classList.toggle('hint', k === shape));
  const wanted = () => plan.pieces[built][0];
  const question = () => (built && plan.pieces[built - 1][0] === wanted() ? 'Another ' : 'Find the ') + wanted() + '!';

  function start(g) {
    game = g;
    plan = null; flying = null; idle = 0;
    hint(null);
    game.setPhase('plans');
    game.tell('What will you build?');
  }

  function choose(which) {
    if (game.phase() !== 'plans') return;
    id = which; plan = PLANS[which];
    built = 0; wrong = 0; idle = 0; squash = 0;
    Sound.snap(2);
    game.setPhase('craft');
    game.tell(question(), `Let's build ${plan.name}! ${question()}`);
  }

  function pick(shape) {
    if (game.phase() !== 'craft' || flying) return;
    idle = 0;
    if (shape !== wanted()) {
      Sound.off();
      game.tell(`That's a ${shape}!`, `That's a ${shape}! Can you find the ${wanted()}?`);
      if (++wrong >= 2) hint(wanted());
      return;
    }
    const box = button(shape).getBoundingClientRect();
    flying = { t: 0, x: box.x + box.width / 2, y: box.y + box.height / 2 };
    wrong = 0;
    hint(null);
  }

  function update(dt) {
    const phase = game.phase();
    idle += dt;
    if (phase === 'plans' && idle > 9) { idle = 0; game.tell('What will you build?'); }
    if (phase === 'craft') {
      squash = Math.max(0, squash - dt * 4);
      if (flying && (flying.t += dt / FLIGHT) >= 1) {
        flying = null; built++; squash = 1; idle = 0;
        Sound.snap(built);
        if (built < plan.pieces.length) game.tell(question());
        else {
          squash = 0;
          game.setPhase('alive');
          Sound.fanfare();
          game.tell(plan.cheer);
          document.getElementById('plan-' + id).classList.add('made');
          for (let i = 0; i < 70; i++) game.confetti();
        }
      }
      if (idle > 8 && !flying && game.phase() === 'craft') { idle = 0; hint(wanted()); game.tell(question()); }
    }
    if (phase === 'alive' && game.since() > SHOW) game.setPhase('done');
  }

  function render(c, time, calm) {
    const { W, H } = game.view(), tall = H > W, low = !tall && H < 500;
    const ground = H - (low ? 56 : tall ? 200 : 190), phase = game.phase();
    Draw.moonscape(c, W, H, ground);
    if (phase === 'plans') return;

    const size = Math.min(1.35, (ground - (low ? 70 : 105)) / 290, (W - 24) / 260);
    const cx = low ? W * 0.36 : W / 2, floor = ground + 10;
    const alive = phase === 'alive' ? Math.min(1, game.since() / SHOW) : 0, wave = calm ? 0 : Math.sin(time * 9);

    // Each finished thing has its own trick, and always ends up back where it was built.
    let x = 0, y = 0, turn = 0;
    if (alive && plan.trick === 'fly') y = -Math.sin(alive * Math.PI) * H * 1.05;
    if (alive && plan.trick === 'drive') x = alive < 0.5 ? alive * 2 * W : (alive - 1) * 2 * W;
    if (alive && plan.trick === 'dance') { turn = wave * 0.12; y = -Math.abs(wave) * 24; }
    if (alive && plan.trick === 'stomp') { turn = wave * 0.05; y = -Math.abs(wave) * 14; x = Math.sin(alive * Math.PI * 2) * 60 * size; }
    if (alive && plan.trick === 'bounce') y = -Math.abs(wave) * 7;

    if (W > 640) {
      const tx = cx + 185 * size, up = alive && !calm ? Math.abs(Math.sin(time * 4)) * 26 : 0;
      Draw.shadow(c, tx, floor + 4, 32 * size);
      c.save(); c.translate(tx, floor + 4 - up); c.scale(size, size);
      Draw.astronaut(c, alive || phase === 'done' ? 'happy' : 'ok', time, calm ? 0 : Math.sin(time * 6));
      c.restore();
    }
    Draw.shadow(c, cx + x, floor + 3, Math.max(20, (118 + y * 0.3) * size));
    c.save();
    c.translate(cx + x, floor + y); c.rotate(turn); c.scale(size, size);
    if (alive && plan.trick === 'fly') Draw.flame(c, 1, time);
    Draw.thing(c, plan, { built, squash, next: phase === 'craft' && !flying ? built : -1, time,
      done: built === plan.pieces.length });
    c.restore();

    if (flying) {
      const [kind, px, py, w, h, color, angle = 0] = plan.pieces[built], t = flying.t;
      c.save();
      c.translate(flying.x + (cx + px * size - flying.x) * t, flying.y + (floor - py * size - flying.y) * t - Math.sin(t * Math.PI) * 60);
      c.scale(size, size); c.rotate(angle * t);
      Draw.piece(c, kind, w, h, color);
      c.restore();
    }
  }

  return { PLANS, start, choose, pick, update, render };
})();
