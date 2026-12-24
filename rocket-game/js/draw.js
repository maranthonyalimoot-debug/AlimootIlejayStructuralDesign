// All the canvas drawing. Rocket parts are drawn upwards from y = 0 at their base,
// centred on x = 0. The sun is at the top left, so shade falls on the right.
const Draw = (() => {
  const TANK_COLORS = ['#ff5a4d', '#ffc928', '#3f8cff'];
  const W = 84, TANK_H = 52, CABIN_H = 92, NOSE_H = 58, BAND_H = 30;
  const ENGINE_H = [30, 42, 56];
  const INK = '#23305e', BLACK = '#2b2f3d';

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

  // White like a Falcon 9, with a coloured stripe so little ones can still choose.
  function tank(c, color) {
    body(c, TANK_H, '#fbfcff', 7);
    c.fillStyle = TANK_COLORS[color]; c.fillRect(-W / 2 + 2, -15, W - 4, 11);
    c.fillStyle = 'rgba(20,20,80,.17)'; c.fillRect(W * 0.2, -15, W * 0.3 - 2, 11);
    shape(c, TANK_COLORS[color], p => { // fuel drop
      p.moveTo(0, -46); p.bezierCurveTo(16, -30, 9, -20, 0, -20); p.bezierCurveTo(-9, -20, -16, -30, 0, -46);
    }, 0);
  }

  function bell(c, x, w, h) {
    shape(c, '#8d99b8', p => {
      p.moveTo(x - w * 0.26, -h); p.lineTo(x + w * 0.26, -h);
      p.quadraticCurveTo(x + w * 0.34, -h * 0.35, x + w / 2, 0); p.lineTo(x - w / 2, 0);
      p.quadraticCurveTo(x - w * 0.34, -h * 0.35, x - w * 0.26, -h);
    }, 3);
    shape(c, '#c7d0e4', p => p.roundRect(x - w / 2 - 1, -6, w + 2, 6, 3), 2.5);
  }
  // Clusters of small bells under a black skirt. The big one is a ring of nine, five of them in view.
  const NOZZLES = [[[0, 34]], [[-25, 25], [25, 25], [0, 27]], [[-34, 17], [34, 17], [-18, 19], [18, 19], [0, 21]]];
  function engine(c, i) {
    for (const [x, w] of NOZZLES[i]) bell(c, x, w, i ? 27 : ENGINE_H[0]);
    if (i) shape(c, BLACK, p => p.roundRect(-W / 2, -ENGINE_H[i], W, ENGINE_H[i] - 25, 5));
  }

  function flame(c, i, time) {
    const long = [58, 98, 140][i] * (1 + 0.13 * Math.sin(time * 40));
    for (const [k, fill] of [[1, '#ff7a1a'], [0.68, '#ffd23f'], [0.36, '#fff8d8']])
      for (const [x, w] of NOZZLES[i]) shape(c, fill, p => {
        p.moveTo(x - w * k / 2, 0);
        p.bezierCurveTo(x - w * k * 0.7, long * k * 0.5, x - 4, long * k * 0.8, x, long * k);
        p.bezierCurveTo(x + 4, long * k * 0.8, x + w * k * 0.7, long * k * 0.5, x + w * k / 2, 0);
      }, 0);
  }

  // Theo's head in a space helmet, about 32 units in radius.
  function theo(c, mood, time) {
    const blink = mood !== 'happy' && time % 3.4 < 0.13;
    circle(c, 0, 0, 32, '#fbfcff', 3);
    for (const s of [-1, 1]) shape(c, '#c7d0e4', p => p.roundRect(s * 32 - 4, -8, 8, 17, 4), 2.5);
    c.save();
    c.beginPath(); c.ellipse(0, 2, 26, 25, 0, 0, 7); c.clip();
    c.fillStyle = '#3b4a86'; c.fillRect(-32, -32, 64, 64);
    oval(c, 0, -3, 24.5, 24, '#1d1b22');            // hair behind
    oval(c, 0, 7, 21.5, 20, '#dda577');             // face
    shape(c, '#1d1b22', p => {                      // short fringe, swept to one side
      p.moveTo(-23, 6); p.quadraticCurveTo(-27, -28, 0, -28); p.quadraticCurveTo(27, -28, 23, 6);
      p.quadraticCurveTo(20, 0, 19, -5); p.lineTo(14, -9); p.lineTo(10, -4); p.lineTo(5, -9); p.lineTo(-1, -4);
      p.lineTo(-7, -7); p.lineTo(-13, -2); p.quadraticCurveTo(-20, -2, -23, 6);
    }, 0);
    c.strokeStyle = '#1d1b22'; c.lineCap = 'round';
    for (const s of [-1, 1]) {
      const x = s * 9.5;
      oval(c, s * 14, 15, 4, 2.6, 'rgba(240,110,90,.45)');
      if (mood === 'happy' || blink) {
        c.beginPath(); c.arc(x, blink ? 5 : 10, 4.5, blink ? 0.2 : Math.PI + 0.2, blink ? Math.PI - 0.2 : -0.2);
        c.lineWidth = 2.6; c.stroke();
      } else {
        oval(c, x, 7.5, 5.6, 5.8, '#fff');
        circle(c, x, 7.5, mood === 'worried' ? 3 : 4.6, '#2a1a14');
        circle(c, x - 1.6, 5.7, 1.6, '#fff');
      }
      c.beginPath(); c.moveTo(x - s * 4, mood === 'worried' ? -3 : -1); c.lineTo(x + s * 4, mood === 'worried' ? 0.5 : -0.5);
      c.lineWidth = 1.8; c.stroke();
    }
    c.beginPath(); c.arc(0, 11.5, 1.8, 0.3, Math.PI - 0.3); c.lineWidth = 1.5; c.strokeStyle = '#a86d48'; c.stroke();
    if (mood === 'happy') shape(c, '#a8323a', p => { p.moveTo(-7, 16); p.quadraticCurveTo(0, 28, 7, 16); p.closePath(); }, 1.5);
    else {
      c.beginPath();
      if (mood === 'worried') c.arc(0, 22, 4, Math.PI + 0.3, -0.3); else c.arc(0, 13.5, 6, 0.4, Math.PI - 0.4);
      c.lineWidth = 2.2; c.strokeStyle = '#8c3f38'; c.stroke();
    }
    oval(c, -15, -12, 4, 9, 'rgba(255,255,255,.5)', 0, 0.7); // shine on the visor
    c.restore();
    c.beginPath(); c.ellipse(0, 2, 26, 25, 0, 0, 7); c.lineWidth = 3; c.strokeStyle = INK; c.stroke();
  }

  // Theo from head to boots, waving. The boots stand on y = 0.
  function astronaut(c, mood, time, wave) {
    const suit = '#fbfcff', trim = '#ff7a1a';
    c.save(); c.translate(0, -94);
    shape(c, '#c7d0e4', p => p.roundRect(-29, 26, 58, 38, 9), 3); // backpack
    for (const s of [-1, 1]) {
      shape(c, suit, p => p.roundRect(s * 11 - 10, 58, 20, 30, 7), 3);
      shape(c, BLACK, p => p.roundRect(s * 12 - 12, 82, 24, 12, 6), 3);
      c.save(); c.translate(s * 20, 36);
      c.rotate(s > 0 ? -2.3 + wave * 0.3 : 0.45);
      shape(c, suit, p => p.roundRect(-8, -5, 16, 34, 8), 3);
      c.fillStyle = trim; c.fillRect(-6.5, 16, 13, 5);
      circle(c, 0, 30, 8.5, trim, 3);
      c.restore();
    }
    shape(c, suit, p => p.roundRect(-22, 25, 44, 44, 13), 3);
    shape(c, '#dfe5f3', p => p.roundRect(-12, 42, 24, 15, 4), 2.5);
    TANK_COLORS.forEach((fill, i) => circle(c, (i - 1) * 7, 49.5, 2.6, fill));
    theo(c, mood, time);
    c.restore();
  }

  // Optional photo of the pilot for the window. Without the file, the cartoon rides instead.
  const photo = new Image();
  photo.src = 'photo/face.jpg';
  const hasPhoto = () => photo.complete && photo.naturalWidth > 0;

  // The photo in a round gold frame, for the finale.
  function medal(c, r) {
    circle(c, 0, 0, r * 1.14, '#ffd23f', r * 0.07);
    c.save(); c.beginPath(); c.arc(0, 0, r, 0, 7); c.clip();
    c.drawImage(photo, -r, -r * 1.03, r * 2, r * 2.06);
    c.restore();
    c.beginPath(); c.arc(0, 0, r, 0, 7); c.lineWidth = r * 0.05; c.strokeStyle = INK; c.stroke();
  }

  // mood null means nobody is inside.
  function cabin(c, mood, time, empty) {
    body(c, CABIN_H, '#fbfcff', 7);
    c.save(); c.beginPath(); c.roundRect(-36, -84, 72, 74, 25); c.clip();
    c.fillStyle = '#31407a'; c.fillRect(-36, -84, 72, 74);
    const framed = hasPhoto() && !empty;
    if (framed) c.drawImage(photo, -36, -84, 72, 74);
    else TANK_COLORS.forEach((fill, i) => circle(c, -14 + i * 14, -74, 3, fill));
    if (framed) { /* the photo fills the window */ } else if (mood && !empty) {
      shape(c, '#fbfcff', p => p.roundRect(-32, -22, 64, 40, 14), 3);
      c.translate(0, -45); theo(c, mood, time);
    } else shape(c, '#5a6bb0', p => p.roundRect(-20, -46, 40, 60, 12), 3); // empty seat
    c.restore();
    c.beginPath(); c.roundRect(-36, -84, 72, 74, 25); c.lineWidth = 4; c.strokeStyle = INK; c.stroke();
    c.save(); c.translate(0, -CABIN_H);
    const cone = p => { p.moveTo(-W / 2, 0); p.bezierCurveTo(-W / 2, -34, -20, -NOSE_H, 0, -NOSE_H); p.bezierCurveTo(20, -NOSE_H, W / 2, -34, W / 2, 0); p.closePath(); };
    shape(c, '#fbfcff', cone);
    shape(c, 'rgba(20,20,80,.15)', p => { p.moveTo(17, -2); p.quadraticCurveTo(17, -34, 3, -NOSE_H + 3); p.bezierCurveTo(22, -NOSE_H + 4, W / 2 - 3, -32, W / 2 - 3, -2); p.closePath(); }, 0);
    c.restore();
  }

  // The black band that carries the grid fins and the name.
  function band(c) {
    for (const s of [-1, 1]) {
      shape(c, '#8d99b8', p => p.roundRect(s * 55 - 13, -25, 26, 19, 3), 3);
      c.lineWidth = 2;
      for (const k of [-5, 5]) { c.beginPath(); c.moveTo(s * 55 + k, -25); c.lineTo(s * 55 + k, -6); c.stroke(); }
      c.beginPath(); c.moveTo(s * 55 - 13, -15.5); c.lineTo(s * 55 + 13, -15.5); c.stroke();
    }
    shape(c, BLACK, p => p.roundRect(-W / 2, -BAND_H, W, BAND_H, 3));
    c.fillStyle = '#fff'; c.font = '800 24px "Baloo 2", system-ui, sans-serif';
    c.textAlign = 'center'; c.textBaseline = 'middle';
    c.fillText('THEO', 0, -BAND_H / 2 + 2);
  }

  // Landing legs lie flat for launch and swing out (open = 1) for the trip home.
  function legs(c, open, drop) {
    for (const s of [-1, 1]) {
      const footX = s * (W / 2 + 6 + open * 38), footY = -52 + open * (52 + drop);
      if (open > 0.1) { c.beginPath(); c.moveTo(s * W / 2, -40); c.lineTo(footX, footY - 4); c.lineWidth = 6; c.strokeStyle = INK; c.stroke(); }
      shape(c, BLACK, p => { p.moveTo(s * (W / 2 - 6), -8); p.lineTo(s * (W / 2 + 7), -10); p.lineTo(footX + s * 5, footY); p.lineTo(footX - s * 6, footY); p.closePath(); }, 3);
    }
  }

  const height = r => (r.engine === null ? 42 : ENGINE_H[r.engine]) + r.tanks.length * TANK_H + BAND_H + CABIN_H + NOSE_H;

  function rocket(c, r, o) {
    if (o.flame) flame(c, r.engine, o.time);
    if (r.engine === null) { // a gap showing where the engine goes
      c.setLineDash([9, 8]);
      shape(c, 'rgba(255,255,255,.4)', p => p.roundRect(-30, -40, 60, 38, 10));
      c.setLineDash([]);
    } else engine(c, r.engine);
    c.save();
    c.translate(0, -(r.engine === null ? 42 : ENGINE_H[r.engine]));
    r.tanks.forEach((color, i) => {
      const last = i === r.tanks.length - 1 ? o.squash || 0 : 0; // newest tank bounces in
      c.save(); c.scale(1 + last * 0.25, 1 - last * 0.3); tank(c, color); c.restore();
      c.translate(0, -TANK_H * (1 - last * 0.3));
    });
    band(c);
    c.translate(0, -BAND_H);
    cabin(c, o.mood, o.time);
    if (o.chute) parachute(c, o.chute);
    c.restore();
    const base = r.engine === null ? 42 : ENGINE_H[r.engine];
    c.save(); c.translate(0, -base); if (r.tanks.length) legs(c, o.chute || 0, base); c.restore();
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

  // ---- Mission 2 ----
  const LANDER_H = 62 + BAND_H + CABIN_H + NOSE_H;
  // The same cabin on a gold landing stage. Its feet stand on y = 0.
  function lander(c, o) {
    if (o.burning) { c.save(); c.translate(0, -8); c.scale(0.9, 0.62); flame(c, 0, o.time); c.restore(); }
    for (const s of [-1, 1]) {
      c.lineCap = 'round';
      for (const [width, color] of [[11, INK], [5, '#c7d0e4']]) {
        c.beginPath(); c.moveTo(s * 40, -52); c.lineTo(s * 76, -6); c.moveTo(s * 40, -26); c.lineTo(s * 64, -21);
        c.lineWidth = width; c.strokeStyle = color; c.stroke();
      }
      shape(c, '#c7d0e4', p => p.roundRect(s * 78 - 17, -8, 34, 9, 4), 3);
    }
    c.save(); c.translate(0, -6); bell(c, 0, 38, 20); c.restore();
    shape(c, '#f2b632', p => p.roundRect(-46, -62, 92, 40, 6));
    c.save(); c.beginPath(); c.roundRect(-44, -60, 88, 36, 5); c.clip(); // crinkled gold foil
    ['#ffd968', '#d9951c', '#ffe794', '#c98514', '#ffd968'].forEach((fill, i) => shape(c, fill, p => {
      const x = -44 + i * 19; p.moveTo(x, -60); p.lineTo(x + 15, -60); p.lineTo(x + 6, -42); p.lineTo(x + 17, -24); p.lineTo(x + 3, -24); p.lineTo(x - 3, -44); p.closePath();
    }, 0));
    c.restore();
    c.save(); c.translate(0, -62); band(c); c.translate(0, -BAND_H); cabin(c, o.mood, o.time, o.empty); c.restore();
  }

  const shadow = (c, x, y, r) => oval(c, x, y, Math.max(1, r), Math.max(1, r * 0.14), 'rgba(40,44,90,.35)');

  function flag(c) {
    shape(c, '#c7d0e4', p => p.roundRect(-3, -118, 6, 118, 3), 2.5);
    shape(c, '#3f8cff', p => { p.moveTo(3, -114); p.quadraticCurveTo(26, -122, 46, -112); p.quadraticCurveTo(60, -106, 70, -110); p.lineTo(70, -68); p.quadraticCurveTo(58, -64, 46, -70); p.quadraticCurveTo(26, -80, 3, -72); p.closePath(); }, 3);
    c.save(); c.translate(36, -93); star(c, 14, '#ffd23f'); c.restore();
  }

  function earth(c, w, h) {
    const r = Math.min(62, w * 0.13, h * 0.13), ex = w * 0.17, ey = Math.max(h * 0.24, r + 60);
    circle(c, ex, ey, r * 1.18, 'rgba(120,200,255,.22)'); // home, far away
    c.save(); c.beginPath(); c.arc(ex, ey, r, 0, 7); c.clip();
    c.fillStyle = '#2f8fe8'; c.fillRect(ex - r, ey - r, r * 2, r * 2);
    oval(c, ex - r * 0.4, ey - r * 0.35, r * 0.42, r * 0.3, '#4fc46a', 0, 0.5);
    oval(c, ex + r * 0.35, ey + r * 0.1, r * 0.3, r * 0.46, '#4fc46a', 0, -0.3);
    oval(c, ex - r * 0.35, ey + r * 0.6, r * 0.3, r * 0.16, '#4fc46a');
    oval(c, ex, ey - r * 0.02, r * 0.7, r * 0.09, 'rgba(255,255,255,.85)', 0, -0.2);
    oval(c, ex + r * 0.1, ey - r * 0.95, r * 0.6, r * 0.2, '#fff');
    oval(c, ex + r * 0.95, ey + r * 0.4, r * 0.7, r * 1.2, 'rgba(15,20,80,.35)');
    c.restore();
  }

  function moonscape(c, w, h, y, withEarth = true) {
    sky(c, w, h, 1);
    if (withEarth) earth(c, w, h);
    shape(c, '#7f86b5', p => { p.moveTo(-10, h); p.lineTo(-10, y - 30); p.bezierCurveTo(w * 0.15, y - 95, w * 0.25, y - 60, w * 0.4, y - 34); p.bezierCurveTo(w * 0.6, y - 60, w * 0.75, y - 110, w + 10, y - 46); p.lineTo(w + 10, h); }, 0);
    const g = c.createLinearGradient(0, y - 30, 0, h);
    g.addColorStop(0, '#e9eaf4'); g.addColorStop(1, '#b3b8d3');
    shape(c, g, p => { p.moveTo(-10, h + 10); p.lineTo(-10, y - 8); p.quadraticCurveTo(w / 2, y - 34, w + 10, y - 6); p.lineTo(w + 10, h + 10); }, 0);
    for (const [a, b, size] of [[0.1, 0.35, 34], [0.42, 0.62, 46], [0.8, 0.3, 28], [0.95, 0.75, 44], [0.16, 0.88, 40], [0.64, 0.9, 26]]) {
      const x = w * a, cy = y + (h - y) * b;
      oval(c, x, cy, size, size * 0.3, '#9298bd');
      oval(c, x + 2, cy + size * 0.07, size * 0.86, size * 0.21, '#a7adcb');
    }
  }

  // ---- Mission 3 ----
  // Stars stream past; nearer ones are bigger and faster.
  function space(c, w, h, moved) {
    const g = c.createLinearGradient(0, 0, 0, h);
    g.addColorStop(0, '#171443'); g.addColorStop(1, '#3f2a80');
    c.fillStyle = g; c.fillRect(0, 0, w, h);
    c.fillStyle = '#fff';
    for (let n = 0; n < 90; n++) {
      const near = n % 3, y = (n * 131.7 + moved * (40 + near * 70)) % (h + 20) - 10;
      c.globalAlpha = 0.35 + near * 0.25;
      c.beginPath(); c.roundRect((n * 197.3) % w, y, 1.6 + near, moved ? 2 + near * 5 : 1.6 + near, 2); c.fill();
    }
    c.globalAlpha = 1;
  }

  function mars(c, x, y, r) {
    circle(c, x, y, r * 1.14, 'rgba(255,150,90,.25)');
    c.save(); c.beginPath(); c.arc(x, y, r, 0, 7); c.clip();
    c.fillStyle = '#ee7b42'; c.fillRect(x - r, y - r, r * 2, r * 2);
    oval(c, x - r * 0.3, y - r * 0.32, r * 0.5, r * 0.2, '#d05c2c', 0, -0.15);
    oval(c, x + r * 0.42, y + r * 0.05, r * 0.42, r * 0.17, '#d05c2c', 0, 0.2);
    oval(c, x - r * 0.35, y + r * 0.42, r * 0.36, r * 0.15, '#f79a62', 0, 0.1);
    for (const [a, b, q] of [[-0.55, 0.08, 0.13], [0.2, 0.55, 0.16], [0.15, -0.45, 0.1]]) {
      circle(c, x + r * a, y + r * b, r * q, '#c04f24');
      circle(c, x + r * (a + 0.02), y + r * (b + 0.03), r * q * 0.76, '#d9683a');
    }
    oval(c, x, y - r * 0.98, r * 0.5, r * 0.18, '#fff6ee');
    oval(c, x + r * 0.95, y + r * 0.35, r * 0.65, r * 1.25, 'rgba(70,15,60,.28)');
    c.restore();
    c.beginPath(); c.arc(x, y, r, 0, 7); c.lineWidth = Math.max(2, r * 0.045); c.strokeStyle = INK; c.stroke();
  }

  function rock(c, r) {
    shape(c, '#9a8fa8', p => {
      [1, 0.86, 1.02, 0.88, 0.98, 0.84, 1.03, 0.9].forEach((q, i) => p.lineTo(Math.cos(i * Math.PI / 4) * r * q, Math.sin(i * Math.PI / 4) * r * q));
      p.closePath();
    });
    for (const [a, b, q] of [[-0.35, -0.3, 0.24], [0.35, 0.1, 0.3], [-0.2, 0.45, 0.17]]) circle(c, r * a, r * b, r * q, '#776c88');
  }

  const slot = c => { c.setLineDash([12, 9]); shape(c, 'rgba(255,255,255,.14)', p => p.roundRect(-W / 2, -TANK_H, W, TANK_H, 7), 0); c.lineWidth = 5; c.strokeStyle = 'rgba(255,255,255,.7)'; c.stroke(); c.setLineDash([]); };
  const arrow = c => shape(c, '#fff', p => { p.moveTo(-16, -11); p.lineTo(4, -11); p.lineTo(4, -26); p.lineTo(32, 0); p.lineTo(4, 26); p.lineTo(4, 11); p.lineTo(-16, 11); p.closePath(); });

  // ---- Mission 4 ----
  const FLOOR = 124;
  const outline = {
    square: p => p.roundRect(-FLOOR / 2, -FLOOR / 2, FLOOR, FLOOR, 6),
    triangle: p => { p.moveTo(-FLOOR / 2 - 14, 40); p.lineTo(0, -44); p.lineTo(FLOOR / 2 + 14, 40); p.closePath(); },
    circle: p => p.arc(0, 0, 33, 0, 7),
  };
  // One building shape, centred on its middle.
  function block(c, kind) {
    if (kind === 'square') { // an open frame: posts, beams and a thin wall
      shape(c, '#3f8cff', outline.square);
      shape(c, '#d5e6ff', p => p.roundRect(-FLOOR / 2 + 13, -FLOOR / 2 + 13, FLOOR - 26, FLOOR - 26, 3), 3);
      for (const x of [-1, 1]) for (const y of [-1, 1]) circle(c, x * (FLOOR / 2 - 6.5), y * (FLOOR / 2 - 6.5), 3.4, '#fff', 2);
    } else if (kind === 'triangle') {
      shape(c, '#ff5a4d', outline.triangle, 4);
      shape(c, 'rgba(20,20,80,.15)', p => { p.moveTo(6, 36); p.lineTo(0, -36); p.lineTo(FLOOR / 2 + 6, 37); p.closePath(); }, 0);
    } else {
      circle(c, 0, 0, 33, '#ffc928', 4);
      circle(c, 0, 0, 24, '#31407a', 3);
      oval(c, -9, -9, 4, 8, 'rgba(255,255,255,.6)', 0, 0.7);
    }
  }
  function cross(c) { // two braces, corner to corner
    const e = FLOOR / 2 - 13;
    c.lineCap = 'round';
    for (const s of [-1, 1]) for (const [width, color] of [[15, INK], [8, '#ffc928']]) {
      c.beginPath(); c.moveTo(-e, -e * s); c.lineTo(e, e * s); c.lineWidth = width; c.strokeStyle = color; c.stroke();
    }
    circle(c, 0, 0, 7, '#fff', 3);
  }

  // Stands on y = 0. o.lean holds the slope of each storey, lower first; the roof and window ride along unbent.
  function house(c, o) {
    const at = (i, draw) => {
      const y = o.slots[i].y, bends = o.slots[i].shape === 'square';
      c.save();
      const [lower, upper] = o.lean, storey = y > FLOOR ? 1 : 0;
      if (bends) { // slope this storey about its own floor, on top of the one below
        c.translate(storey * lower * FLOOR, -storey * FLOOR);
        c.transform(1, 0, storey ? -upper : -lower, 1, 0, 0);
        c.translate(0, -FLOOR / 2);
      } else c.translate(lower * FLOOR + upper * (Math.min(y, FLOOR * 2) - FLOOR), -y);
      draw();
      c.restore();
    };
    o.slots.forEach((slot, i) => {
      if (i < o.built) at(i, () => {
        const k = i === o.built - 1 && !o.braces ? o.squash : 0;
        c.scale(1 + k * 0.1, 1 - k * 0.1);
        block(c, slot.shape);
        if (slot.shape === 'square' && o.braces > i) cross(c);
        if (slot.shape === 'circle' && o.lit) { // Theo is home, with the light on
          circle(c, 0, 0, 24, '#ffe9a0', 3);
          c.save(); c.beginPath(); c.arc(0, 0, 23, 0, 7); c.clip();
          if (hasPhoto()) c.drawImage(photo, -23, -23.7, 46, 47.4); else { c.scale(0.72, 0.72); theo(c, 'happy', o.time); }
          c.restore();
        }
      });
    });
    // Dashed places still to fill. The one to fill now is brighter.
    o.slots.forEach((slot, i) => {
      if (i < o.built || slot.shape === 'circle' && o.built < 2 && i !== o.next) return;
      at(i, () => {
        const now = i === o.next;
        c.setLineDash([13, 10]);
        shape(c, now ? `rgba(255,255,255,${0.38 + 0.18 * Math.sin(o.time * 5)})` : 'rgba(255,255,255,.08)', outline[slot.shape], 0);
        c.lineWidth = now ? 6 : 3; c.strokeStyle = now ? '#fff' : 'rgba(255,255,255,.5)'; c.stroke();
        c.setLineDash([]);
      });
    });
  }

  // ---- Mission 5 ----
  const edge = {
    square: (p, w, h) => p.roundRect(-w / 2, -h / 2, w, h, 5),
    rectangle: (p, w, h) => p.roundRect(-w / 2, -h / 2, w, h, 5),
    triangle: (p, w, h) => { p.moveTo(-w / 2, h / 2); p.lineTo(0, -h / 2); p.lineTo(w / 2, h / 2); p.closePath(); },
    circle: (p, w) => p.arc(0, 0, w / 2, 0, 7),
  };
  function piece(c, kind, w, h, color) {
    c.save(); c.beginPath(); edge[kind](c, w, h); c.clip();
    c.fillStyle = color; c.fillRect(-w / 2, -h / 2, w, h);
    c.fillStyle = 'rgba(20,20,80,.15)'; c.fillRect(w * 0.18, -h / 2, w, h);
    c.fillStyle = 'rgba(255,255,255,.35)'; c.fillRect(-w * 0.36, -h / 2, w * 0.1, h);
    c.restore();
    c.beginPath(); edge[kind](c, w, h);
    c.lineWidth = 4; c.lineJoin = 'round'; c.strokeStyle = INK; c.stroke();
  }

  // A thing made of pieces, standing on y = 0, with dashed gaps for the missing ones.
  function thing(c, plan, o) {
    const { pieces, mouth } = plan;
    pieces.forEach(([kind, x, y, w, h, color, turn = 0], i) => {
      if (i >= o.built) return;
      const k = i === o.built - 1 ? o.squash || 0 : 0;
      c.save(); c.translate(x, -y); c.scale(1 + k * 0.12, 1 - k * 0.12); c.rotate(turn);
      piece(c, kind, w, h, color);
      if (o.done && o.window !== false && plan.photo === i) { // Theo looks out of the finished window
        const r = w * 0.4;
        circle(c, 0, 0, r, '#ffe9a0', 3);
        c.save(); c.beginPath(); c.arc(0, 0, r - 1, 0, 7); c.clip();
        if (hasPhoto()) c.drawImage(photo, -r, -r * 1.03, r * 2, r * 2.06); else { c.scale(r / 31, r / 31); theo(c, 'happy', o.time); }
        c.restore();
      }
      if (o.done && plan.eyes && kind === 'circle' && w < 30) circle(c, 0, 0, 6.5, INK);
      c.restore();
    });
    if (o.done && mouth) { c.beginPath(); c.arc(mouth[0], -mouth[1], mouth[2], 0.3, Math.PI - 0.3); c.lineWidth = 4; c.lineCap = 'round'; c.strokeStyle = INK; c.stroke(); }
    pieces.forEach(([kind, x, y, w, h, , turn = 0], i) => {
      if (i < o.built) return;
      const now = i === o.next, onTop = kind === 'circle' && w < 60; // small circles sit on pale pieces
      c.save(); c.translate(x, -y); c.rotate(turn);
      c.setLineDash([12, 9]);
      c.beginPath(); edge[kind](c, w, h);
      c.fillStyle = now ? `rgba(255,255,255,${0.42 + 0.2 * Math.sin(o.time * 5)})` : 'rgba(255,255,255,.07)'; c.fill();
      if (now && onTop) { c.lineWidth = 10; c.strokeStyle = INK; c.stroke(); }
      c.lineWidth = now ? 6 : 3; c.strokeStyle = now ? '#fff' : 'rgba(255,255,255,.5)'; c.stroke();
      c.restore();
    });
  }

  return { piece, thing, FLOOR, block, house, space, mars, rock, slot, arrow, LANDER_H, lander, moonscape, shadow, flag, TANK_COLORS, TANK_H, ENGINE_H, INK, height, rocket, astronaut, medal, hasPhoto, tank, engine, flame, star, balloon, cloud, sky, sun, island, circle, shape };
})();
