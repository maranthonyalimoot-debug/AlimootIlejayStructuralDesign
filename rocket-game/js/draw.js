// All the canvas drawing. Rocket parts are drawn upwards from y = 0 at their base,
// centred on x = 0. The sun is at the top left, so shade falls on the right.
const Draw = (() => {
  const TANK_COLORS = ['#ff5a4d', '#ffc928', '#3f8cff'];
  const W = 84, TANK_H = 52, CABIN_H = 86, NOSE_H = 54;
  const ENGINE_H = [30, 42, 56];
  const INK = '#23305e';

  function shape(c, fill, path, line = 4) {
    c.beginPath();
    path(c);
    c.fillStyle = fill;
    c.fill();
    if (line) { c.lineWidth = line; c.strokeStyle = INK; c.lineJoin = 'round'; c.stroke(); }
  }
  const circle = (c, x, y, r, fill, line = 0) => shape(c, fill, p => p.arc(x, y, r, 0, 7), line);
  const oval = (c, x, y, rx, ry, fill, line = 0, turn = 0) => shape(c, fill, p => p.ellipse(x, y, rx, ry, turn, 0, 7), line);

  function body(c, h, fill, r) {
    const p = q => q.roundRect(-W / 2, -h, W, h, r);
    c.save();
    c.beginPath(); p(c); c.clip();
    c.fillStyle = fill; c.fillRect(-W / 2, -h, W, h);
    c.fillStyle = 'rgba(20,20,80,.17)'; c.fillRect(W * 0.2, -h, W, h);
    c.fillStyle = 'rgba(255,255,255,.45)'; c.fillRect(-W * 0.36, -h, 9, h);
    c.restore();
    c.beginPath(); p(c); c.lineWidth = 4; c.strokeStyle = INK; c.stroke();
  }

  function tank(c, color) {
    body(c, TANK_H, TANK_COLORS[color], 13);
    shape(c, 'rgba(255,255,255,.92)', p => { // fuel drop
      p.moveTo(0, -42); p.bezierCurveTo(20, -20, 11, -9, 0, -9); p.bezierCurveTo(-11, -9, -20, -20, 0, -42);
    }, 0);
  }

  function bell(c, x, w, h) {
    shape(c, '#8d99b8', p => {
      p.moveTo(x - w * 0.28, -h); p.lineTo(x + w * 0.28, -h);
      p.quadraticCurveTo(x + w * 0.34, -h * 0.35, x + w / 2, 0); p.lineTo(x - w / 2, 0);
      p.quadraticCurveTo(x - w * 0.34, -h * 0.35, x - w * 0.28, -h);
    });
    shape(c, '#c7d0e4', p => p.roundRect(x - w / 2 - 2, -9, w + 4, 9, 4), 3);
  }
  function engine(c, i) {
    if (i === 0) bell(c, 0, 34, ENGINE_H[0]);
    if (i === 1) bell(c, 0, 64, ENGINE_H[1]);
    if (i === 2) { bell(c, -27, 48, ENGINE_H[2]); bell(c, 27, 48, ENGINE_H[2]); bell(c, 0, 56, ENGINE_H[2]); }
  }

  function flame(c, i, time) {
    const nozzles = [[[0, 30]], [[0, 56]], [[-27, 42], [27, 42], [0, 54]]][i];
    const long = [58, 98, 140][i] * (1 + 0.13 * Math.sin(time * 40));
    for (const [k, fill] of [[1, '#ff7a1a'], [0.68, '#ffd23f'], [0.36, '#fff8d8']])
      for (const [x, w] of nozzles) shape(c, fill, p => {
        p.moveTo(x - w * k / 2, 0);
        p.bezierCurveTo(x - w * k * 0.7, long * k * 0.5, x - 4, long * k * 0.8, x, long * k);
        p.bezierCurveTo(x + 4, long * k * 0.8, x + w * k * 0.7, long * k * 0.5, x + w * k / 2, 0);
      }, 0);
  }

  // Tala is a tarsier: enormous eyes, thin round ears.
  function tala(c, mood, time) {
    const blink = mood !== 'happy' && time % 3.4 < 0.13;
    for (const s of [-1, 1]) {
      oval(c, s * 23, -15, 8, 12, '#a8693a', 2.5, s * 0.5);
      oval(c, s * 23, -14, 4, 7, '#f6b79a', 0, s * 0.5);
    }
    oval(c, 0, 1, 25, 22, '#c4844d', 2.5);
    oval(c, 0, 13, 11, 8, '#f3d3ab');
    for (const s of [-1, 1]) {
      const x = s * 11.5;
      if (mood === 'happy' || blink) {
        c.beginPath(); c.arc(x, blink ? -7 : 2, 8, blink ? 0.3 : Math.PI + 0.2, blink ? Math.PI - 0.3 : -0.2);
        c.lineWidth = 4; c.lineCap = 'round'; c.strokeStyle = INK; c.stroke();
      } else {
        circle(c, x, -2, 11.5, '#ffb52e', 2.5);
        circle(c, x, -2, mood === 'worried' ? 4 : 7, INK);
        circle(c, x - 3, -5, 2.6, '#fff');
      }
    }
    oval(c, 0, 9, 3.4, 2.4, INK);
    c.beginPath();
    if (mood === 'worried') c.arc(0, 19, 4, Math.PI + 0.3, -0.3); else c.arc(0, 11, 6, 0.3, Math.PI - 0.3);
    c.lineWidth = 2.6; c.lineCap = 'round'; c.strokeStyle = INK; c.stroke();
  }

  function cabin(c, mood, time) {
    body(c, CABIN_H, '#fffaf0', 14);
    circle(c, 0, -43, 34, '#ff8fb1', 4);
    circle(c, 0, -43, 28, '#9be3ff', 3);
    c.save(); c.beginPath(); c.arc(0, -43, 27, 0, 7); c.clip();
    c.translate(0, -39); tala(c, mood, time);
    c.restore();
    c.save(); c.translate(0, -CABIN_H);
    shape(c, '#ff8fb1', p => { p.moveTo(-W / 2, 0); p.quadraticCurveTo(-34, -40, 0, -NOSE_H); p.quadraticCurveTo(34, -40, W / 2, 0); p.closePath(); });
    shape(c, 'rgba(20,20,80,.15)', p => { p.moveTo(17, -2); p.quadraticCurveTo(18, -28, 2, -NOSE_H + 5); p.quadraticCurveTo(32, -34, W / 2 - 3, -2); p.closePath(); }, 0);
    c.restore();
  }

  function fins(c) {
    for (const s of [-1, 1]) shape(c, s < 0 ? '#ff8fb1' : '#e56f96', p => {
      p.moveTo(s * W / 2, -46); p.quadraticCurveTo(s * 70, -34, s * 74, 12); p.quadraticCurveTo(s * 58, -4, s * W / 2, -5); p.closePath();
    });
  }

  const height = r => (r.engine === null ? 42 : ENGINE_H[r.engine]) + r.tanks.length * TANK_H + CABIN_H + NOSE_H;

  function rocket(c, r, o) {
    if (o.flame) flame(c, r.engine, o.time);
    if (r.engine === null) { // a gap showing where the engine goes
      c.setLineDash([9, 8]);
      shape(c, 'rgba(255,255,255,.4)', p => p.roundRect(-30, -40, 60, 38, 10));
      c.setLineDash([]);
    } else engine(c, r.engine);
    c.save();
    c.translate(0, -(r.engine === null ? 42 : ENGINE_H[r.engine]));
    fins(c);
    r.tanks.forEach((color, i) => {
      const last = i === r.tanks.length - 1 ? o.squash || 0 : 0; // newest tank bounces in
      c.save(); c.scale(1 + last * 0.25, 1 - last * 0.3); tank(c, color); c.restore();
      c.translate(0, -TANK_H * (1 - last * 0.3));
    });
    cabin(c, o.mood, o.time);
    if (o.chute) parachute(c, o.chute);
    c.restore();
  }

  function parachute(c, k) {
    c.save();
    c.translate(0, -CABIN_H - NOSE_H + 4);
    c.scale(k, k);
    c.lineWidth = 3; c.strokeStyle = INK;
    for (const x of [-92, -32, 32, 92]) { c.beginPath(); c.moveTo(0, 0); c.lineTo(x, -88); c.stroke(); }
    const xs = [-94, -34, 34, 94];
    ['#ffd23f', '#ff5a4d', '#ffd23f'].forEach((fill, i) => shape(c, fill, p => {
      p.moveTo(xs[i], -86); p.quadraticCurveTo(xs[i] * 0.95, -160, 0, -176);
      p.quadraticCurveTo(xs[i + 1] * 0.95, -160, xs[i + 1], -86);
      p.quadraticCurveTo((xs[i] + xs[i + 1]) / 2, -104, xs[i], -86);
    }));
    c.restore();
  }

  function starPath(p, r, inner = 0.58) {
    for (let i = 0; i < 10; i++) {
      const a = -Math.PI / 2 + i * Math.PI / 5, q = i % 2 ? r * inner : r;
      p.lineTo(Math.cos(a) * q, Math.sin(a) * q);
    }
    p.closePath();
  }
  function star(c, r, fill, face, time) {
    c.lineJoin = 'round';
    shape(c, fill, p => starPath(p, r), r * 0.12);
    if (!face) return;
    for (const s of [-1, 1]) {
      if (face === 'happy') { c.beginPath(); c.arc(s * r * 0.24, 0, r * 0.12, Math.PI, 0); c.lineWidth = r * 0.07; c.strokeStyle = INK; c.stroke(); }
      else oval(c, s * r * 0.24, -r * 0.05, r * 0.08, time % 4 < 0.15 ? 1 : r * 0.13, INK);
      circle(c, s * r * 0.42, r * 0.17, r * 0.09, '#ff9a7a');
    }
    c.beginPath(); c.arc(0, r * 0.12, r * 0.17, 0.2, Math.PI - 0.2);
    c.lineWidth = r * 0.07; c.lineCap = 'round'; c.strokeStyle = INK; c.stroke();
  }

  function balloon(c, r, fill) {
    c.beginPath(); c.moveTo(0, r); c.quadraticCurveTo(9, r * 1.5, 0, r * 2.1); c.lineWidth = 3; c.strokeStyle = INK; c.stroke();
    oval(c, 0, 0, r * 0.86, r, fill, 4);
    oval(c, -r * 0.35, -r * 0.4, r * 0.14, r * 0.26, 'rgba(255,255,255,.8)', 0, 0.5);
  }

  function cloud(c, x, y, s, alpha) {
    c.save(); c.translate(x, y); c.scale(s, s); c.globalAlpha = alpha;
    const puffs = [[-58, 0, 30], [-22, -20, 40], [26, -14, 36], [60, 2, 26]];
    c.fillStyle = '#cdeafb'; for (const [a, b, r] of puffs) { c.beginPath(); c.arc(a, b + 9, r, 0, 7); c.fill(); }
    c.fillStyle = '#fff'; for (const [a, b, r] of puffs) { c.beginPath(); c.arc(a, b, r, 0, 7); c.fill(); }
    c.restore();
  }

  const mix = (a, b, t) => a.map((v, i) => Math.round(v + (b[i] - v) * t));
  const SKY = [ // height from 0 to 1, colour at the top, colour at the bottom
    [0, [31, 160, 238], [178, 236, 255]], [0.4, [52, 104, 214], [120, 200, 250]],
    [0.7, [52, 44, 140], [222, 120, 190]], [1, [24, 20, 78], [88, 58, 170]],
  ];
  function sky(c, w, h, k) {
    k = Math.min(1, Math.max(0, k));
    let i = 0;
    while (i < SKY.length - 2 && k > SKY[i + 1][0]) i++;
    const t = (k - SKY[i][0]) / (SKY[i + 1][0] - SKY[i][0]);
    const g = c.createLinearGradient(0, 0, 0, h);
    g.addColorStop(0, `rgb(${mix(SKY[i][1], SKY[i + 1][1], t)})`);
    g.addColorStop(1, `rgb(${mix(SKY[i][2], SKY[i + 1][2], t)})`);
    c.fillStyle = g; c.fillRect(0, 0, w, h);
    if (k > 0.45) {
      c.fillStyle = '#fff';
      for (let n = 0; n < 70; n++) {
        c.globalAlpha = Math.min(1, (k - 0.45) * 2.5) * (0.4 + (n % 5) * 0.13);
        c.beginPath(); c.arc((n * 197.3) % w, (n * 131.7) % h, 1 + (n % 3) * 0.8, 0, 7); c.fill();
      }
      c.globalAlpha = 1;
    }
  }

  function palm(c, x, y, s, lean) {
    c.save(); c.translate(x, y); c.scale(s, s);
    shape(c, '#a9713f', p => { p.moveTo(-10, 0); p.quadraticCurveTo(lean * 0.3 - 6, -80, lean - 5, -150); p.lineTo(lean + 6, -150); p.quadraticCurveTo(lean * 0.3 + 12, -70, 12, 0); p.closePath(); }, 3.5);
    c.translate(lean, -150);
    for (const [a, fill] of [[-2.9, '#1f9e58'], [-0.25, '#1f9e58'], [-2.3, '#35bf6b'], [-0.85, '#35bf6b'], [2.75, '#2bb062'], [0.4, '#2bb062']]) {
      c.save(); c.rotate(a);
      shape(c, fill, p => { p.moveTo(0, 0); p.quadraticCurveTo(44, -30, 88, 12); p.quadraticCurveTo(42, 4, 0, 10); p.closePath(); }, 3);
      c.restore();
    }
    circle(c, -6, 7, 8, '#7a4a25', 3); circle(c, 9, 9, 8, '#7a4a25', 3);
    c.restore();
  }

  function sun(c, x, y) {
    circle(c, x, y, 66, 'rgba(255,243,176,.35)');
    circle(c, x, y, 46, '#fff3b0');
  }

  // y is the screen height of the ground; cx is where the launch pad sits.
  function island(c, w, h, y, cx) {
    if (y > h + 420) return;
    const sea = y - 86;
    const mx = cx + Math.min(w * 0.3, 330); // a perfect-cone volcano on the horizon
    const cone = c.createLinearGradient(mx - 150, 0, mx + 190, 0);
    cone.addColorStop(0, '#8fb3e6'); cone.addColorStop(0.5, '#7294d4'); cone.addColorStop(1, '#5a78bd');
    shape(c, cone, p => { p.moveTo(mx - 300, sea + 4); p.quadraticCurveTo(mx - 70, sea - 50, mx - 20, sea - 215); p.quadraticCurveTo(mx, sea - 206, mx + 20, sea - 215); p.quadraticCurveTo(mx + 70, sea - 50, mx + 300, sea + 4); }, 0);
    cloud(c, mx + 34, sea - 236, 0.42, 0.9);
    const water = c.createLinearGradient(0, sea, 0, y + 40);
    water.addColorStop(0, '#1b8fd6'); water.addColorStop(1, '#3fd0d4');
    c.fillStyle = water; c.fillRect(0, sea, w, h);
    c.fillStyle = 'rgba(255,255,255,.55)';
    for (let i = 0; i < 12; i++) c.fillRect((i * 173) % w, sea + 14 + (i * 29) % 44, 26 + (i % 3) * 12, 3);
    shape(c, '#ffe2a0', p => { p.moveTo(-10, h + 500); p.lineTo(-10, y - 8); p.quadraticCurveTo(w * 0.3, y - 42, cx, y - 26); p.quadraticCurveTo(w * 0.8, y - 40, w + 10, y - 2); p.lineTo(w + 10, h + 500); }, 0);
    shape(c, '#5fcf5a', p => { p.moveTo(-10, h + 500); p.lineTo(-10, y + 10); p.quadraticCurveTo(cx, y - 32, w + 10, y + 14); p.lineTo(w + 10, h + 500); }, 0);
    palm(c, cx - Math.min(w * 0.38, 270), y + 12, 1.05, -22);
    palm(c, cx - Math.min(w * 0.38, 270) + 56, y + 20, 0.72, 26);
    if (w > 640) palm(c, cx + 330, y + 16, 1, 28);
    oval(c, cx, y + 13, 116, 17, 'rgba(20,70,50,.35)');
    shape(c, '#b9c3da', p => p.roundRect(cx - 98, y, 196, 20, 7));
    for (let i = 0; i < 5; i++) shape(c, '#ffd23f', p => { const x = cx - 84 + i * 38; p.moveTo(x, y + 18); p.lineTo(x + 10, y + 2); p.lineTo(x + 22, y + 2); p.lineTo(x + 12, y + 18); p.closePath(); }, 0);
  }

  return { TANK_COLORS, TANK_H, CABIN_H, ENGINE_H, INK, height, rocket, tank, engine, flame, star, balloon, cloud, sky, sun, island, circle, shape };
})();
