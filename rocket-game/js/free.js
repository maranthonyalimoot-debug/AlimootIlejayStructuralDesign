// Free building: drag shapes anywhere. There is no right answer.
// Tap a piece to change its colour, or drop it back on the shapes to put it away.
// `game` is the set of shared helpers that game.js passes in.
const Free = (() => {
  const COLORS = ['#ff5a4d', '#ffc928', '#3f8cff', '#35bf6b', '#a56bf0', '#ff8a3d', '#fbfcff'];
  const SIZE = { square: [84, 84], rectangle: [130, 52], triangle: [96, 80], circle: [80, 80] };
  const MOST = 30;
  const pieces = []; // kept while the page is open, so leaving and coming back loses nothing
  const held = new Map(); // finger -> the piece it is moving
  let game, next = 0;

  function start(g) {
    game = g;
    held.clear();
    game.setPhase('free');
    game.tell('Build anything!', 'Build anything you like! Drag the shapes!');
  }

  // Positions are measured from the middle of the ground, so turning the phone keeps the creation together.
  function spots() {
    const { W, H } = game.view(), tall = H > W, low = !tall && H < 500;
    const ground = H - (low ? 56 : tall ? 200 : 190);
    return { W, H, low, ground, mid: low ? W * 0.36 : W / 2, size: Math.min(1.1, (ground - 60) / 420, W / 390) };
  }
  const local = (x, y) => { const s = spots(); return [(x - s.mid) / s.size, (y - s.ground) / s.size]; };

  function add(kind, event) {
    if (game.phase() !== 'free') return;
    if (pieces.length >= MOST) { Sound.off(); game.tell("That's a lot of shapes!"); return; }
    const [w, h] = SIZE[kind], piece = { kind, w, h, color: next++ % COLORS.length, x: 0, y: 0, seed: Math.random() * 6 };
    pieces.push(piece);
    Sound.snap(pieces.length % 6);
    game.tell({ square: 'Square!', rectangle: 'Rectangle!', triangle: 'Triangle!', circle: 'Circle!' }[kind]);
    piece.x = (Math.random() - 0.5) * 150; piece.y = -110 - Math.random() * 130; // where a simple tap puts it
    if (event && event.type === 'pointerdown') held.set(event.pointerId, { piece, dx: 0, dy: 0, fromX: event.clientX, fromY: event.clientY, moved: false, isNew: true });
  }

  function grab(event) {
    if (game.phase() !== 'free') return;
    const [x, y] = local(event.clientX, event.clientY);
    for (let i = pieces.length - 1; i >= 0; i--) {
      const p = pieces[i];
      if (Math.abs(x - p.x) > p.w / 2 + 8 || Math.abs(y - p.y) > p.h / 2 + 8) continue;
      pieces.push(pieces.splice(i, 1)[0]); // bring it to the front
      held.set(event.pointerId, { piece: p, dx: p.x - x, dy: p.y - y, fromX: event.clientX, fromY: event.clientY, moved: false });
      return;
    }
  }

  function drag(event) {
    const h = held.get(event.pointerId);
    if (!h) return;
    if (!h.moved && Math.hypot(event.clientX - h.fromX, event.clientY - h.fromY) < 12) return; // a wobbly tap is still a tap
    h.moved = true;
    const [x, y] = local(event.clientX, event.clientY);
    h.piece.x = x + h.dx; h.piece.y = y + h.dy;
  }

  function drop(event) {
    const h = held.get(event.pointerId);
    if (!h) return;
    held.delete(event.pointerId);
    const p = h.piece;
    if (!h.moved) {
      if (!h.isNew) { p.color = (p.color + 1) % COLORS.length; Sound.pop(p.color); }
      return;
    }
    const tray = document.getElementById('tray').querySelectorAll('.tile');
    const onTray = [...tray].some(t => { const b = t.getBoundingClientRect(); return event.clientX > b.left && event.clientX < b.right && event.clientY > b.top && event.clientY < b.bottom; });
    if (onTray && event.type === 'pointerup') { pieces.splice(pieces.indexOf(p), 1); Sound.off(); return; }
    const s = spots(); // keep a corner of every piece within reach
    p.x = Math.max((20 - s.mid) / s.size, Math.min((s.W - 20 - s.mid) / s.size, p.x));
    p.y = Math.max((90 - s.ground) / s.size, Math.min(30, p.y));
    Sound.snap(1);
  }

  function clear() {
    if (game.phase() !== 'free' || !pieces.length) return;
    const s = spots();
    for (const p of pieces) game.burst(s.mid + p.x * s.size, s.ground + p.y * s.size, COLORS[p.color]);
    pieces.length = 0;
    held.clear();
    Sound.off();
    game.tell('All clean!');
  }

  function show() {
    if (game.phase() !== 'free') return;
    if (!pieces.length) { Sound.off(); game.tell('Pick a shape!'); return; }
    held.clear();
    game.setPhase('party');
    Sound.fanfare();
    game.tell('Wow! Look what Theo made!');
    for (let i = 0; i < 90; i++) game.confetti();
  }

  function update() {
    if (game.phase() === 'party' && game.since() > 3.6) { game.setPhase('free'); game.tell('Keep building!'); }
  }

  function render(c, time, calm) {
    const s = spots(), party = game.phase() === 'party' && !calm;
    Draw.moonscape(c, s.W, s.H, s.ground);
    c.save();
    c.translate(s.mid, s.ground - (party ? Math.abs(Math.sin(time * 6)) * 22 : 0)); c.scale(s.size, s.size);
    const lifted = new Set([...held.values()].filter(h => h.moved).map(h => h.piece));
    for (const p of pieces) {
      c.save(); c.translate(p.x, p.y);
      if (party) c.rotate(Math.sin(time * 9 + p.seed) * 0.12);
      if (lifted.has(p)) c.scale(1.1, 1.1);
      Draw.piece(c, p.kind, p.w, p.h, COLORS[p.color]);
      c.restore();
    }
    c.restore();
  }

  return { start, pick: add, grab, drag, drop, clear, show, update, render };
})();
