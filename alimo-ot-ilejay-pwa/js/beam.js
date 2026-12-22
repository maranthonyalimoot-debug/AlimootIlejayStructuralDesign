// Interactive simply supported beam: move the load, and the reactions, the moment
// diagram and the beam's own depth follow. Plain statics, for illustration only.
(() => {
  const svg = document.getElementById('beamSvg');
  if (!svg) return;
  const posIn = document.getElementById('beamPos'), loadIn = document.getElementById('beamLoad');
  const still = matchMedia('(prefers-reduced-motion: reduce)');
  const L = 6;                 // span, m
  const WIDTH = 300, RN = 4;   // beam width in mm, assumed design resistance factor in MPa
  const COVER = 65, MIN = 400; // mm; MIN is span/16 = 375 rounded up

  const solve = (a, P) => {
    const M = P * a * (L - a) / L;
    const d = Math.sqrt(M * 1e6 / (RN * WIDTH)) + COVER;
    return { M, Ra: P * (L - a) / L, Rb: P * a / L, depth: Math.max(MIN, Math.ceil(d / 50) * 50) };
  };
  const now = { a: 3, P: 100, depth: 450 };
  let raf = 0;

  function draw() {
    const w = svg.clientWidth, small = w < 600, H = small ? 400 : 430;
    const pad = small ? 34 : 70, span = w - pad * 2, X = (m) => pad + m / L * span;
    const { a, P } = now, { M, Ra, Rb } = solve(a, P);
    const top = 130, thick = now.depth / 15, base = 330;

    // Elastic deflection of a point load, exaggerated so it can be seen
    const defl = (m) => {
      const [p, q] = m <= a ? [m, L - a] : [L - m, a];
      return P * q * p * (L * L - q * q - p * p) / (6 * L) / 450 * 14 * (450 / now.depth) ** 3;
    };
    const pts = Array.from({ length: 49 }, (_, i) => i * L / 48);
    const line = (off) => pts.map((m) => `${X(m).toFixed(1)},${(top + off + defl(m)).toFixed(1)}`);
    const tip = top + defl(a), peak = base - M / 300 * 90, arrow = 34 + P * 0.22;
    const support = top + thick;
    const flip = X(a) > w - 130;

    svg.setAttribute('viewBox', `0 0 ${w} ${H}`);
    svg.style.height = H + 'px';
    svg.innerHTML = `
      <polygon class="b-beam" points="${line(0).join(' ')} ${line(thick).reverse().join(' ')}"/>
      <path class="b-line" d="M${X(0)} ${support}l-13 22h26z M${X(L) - 13} ${support + 26}h26"/>
      <circle class="b-line" cx="${X(L)}" cy="${support + 12}" r="11"/>
      <path class="b-load" d="M${X(a)} ${tip - arrow}V${tip - 12}"/>
      <path class="b-head" d="M${X(a)} ${tip - 1}l-9 -17h18z"/>
      <text class="b-strong" x="${X(a) + (flip ? -14 : 14)}" y="${tip - arrow + 12}" text-anchor="${flip ? 'end' : 'start'}">${Math.round(P)} kN</text>
      <text x="${X(0) - (small ? 14 : 0)}" y="${support + 52}" text-anchor="${small ? 'start' : 'middle'}">${Ra.toFixed(0)} kN up</text>
      <text x="${X(L) + (small ? 14 : 0)}" y="${support + 52}" text-anchor="${small ? 'end' : 'middle'}">${Rb.toFixed(0)} kN up</text>
      <polygon class="b-moment" points="${X(0)},${base} ${X(a)},${peak} ${X(L)},${base}"/>
      <path class="b-line" d="M${X(0)} ${base}H${X(L)}"/>
      <text class="b-strong" x="${Math.min(Math.max(X(a), pad + 50), w - pad - 50)}" y="${peak - 10}" text-anchor="middle">${M.toFixed(0)} kN·m</text>
      <text x="${X(0)}" y="${base + 28}">Bending moment</text>
      <text x="${X(L)}" y="${base + 28}" text-anchor="end">${L} m span</text>`;
  }

  function tick() {
    raf = 0;
    const a = +posIn.value, P = +loadIn.value, goal = { a, P, depth: solve(a, P).depth };
    let moving = false;
    for (const k in goal) {
      const gap = goal[k] - now[k];
      if (still.matches || Math.abs(gap) < 0.005 * (k === 'a' ? 1 : 20)) now[k] = goal[k];
      else { now[k] += gap * 0.22; moving = true; }
    }
    draw();
    if (moving) raf = requestAnimationFrame(tick);
  }
  function update() {
    const a = +posIn.value, P = +loadIn.value;
    document.getElementById('beamPosOut').textContent = `${a.toFixed(1)} m from left`;
    document.getElementById('beamLoadOut').textContent = `${P} kN`;
    document.getElementById('beamDepth').textContent = `${solve(a, P).depth} mm`;
    raf ||= requestAnimationFrame(tick);
  }
  posIn.addEventListener('input', update);
  loadIn.addEventListener('input', update);

  // Dragging anywhere on the drawing moves the load too
  const grab = (e) => {
    const box = svg.getBoundingClientRect(), pad = box.width < 600 ? 34 : 70;
    posIn.value = (e.clientX - box.left - pad) / (box.width - pad * 2) * L;
    update();
  };
  svg.addEventListener('pointerdown', (e) => { svg.setPointerCapture(e.pointerId); grab(e); });
  svg.addEventListener('pointermove', (e) => { if (svg.hasPointerCapture(e.pointerId)) grab(e); });
  new ResizeObserver(draw).observe(svg.parentElement);
  update();
})();
