// The 3D tower behind the hero and the load-path chapters.
// Every member type (slabs, beams, columns...) is one instanced mesh with its own
// "build" value from 0 to 1; changing the targets assembles or strips the building.
import * as THREE from './vendor/three.module.min.js';

const stage = document.getElementById('stage');
const canvas = document.getElementById('tower');
const steps = [...document.querySelectorAll('[data-step]')];
const still = matchMedia('(prefers-reduced-motion: reduce)');
const GROUND = '#cdd1cc', HIGHLIGHT = new THREE.Color('#ffcf00');

const FLOORS = 20, STOREY = 3.2, TOP = FLOORS * STOREY, PODIUM = 3;
const XS = [-12, -6, 0, 6, 12], ZS = [-9, -3, 3, 9];

// One entry per chapter: which members stand, which is highlighted, camera, lean, ground opacity.
const ALL = { piles: 1, mat: 1, columns: 1, walls: 1, beams: 1, slabs: 1, crown: 1 };
const VIEWS = {
  hero:    { show: ALL, cam: [36, 11, 178, 33], phone: 2.1 },
  slabs:   { show: { ...ALL, crown: 0 }, hi: ['slabs'], cam: [52, 24, 165, 31] },
  beams:   { show: { ...ALL, crown: 0, slabs: 0 }, hi: ['beams'], cam: [30, 20, 160, 31] },
  columns: { show: { ...ALL, crown: 0, slabs: 0, beams: 0 }, hi: ['columns', 'walls'], cam: [22, 12, 165, 31] },
  lateral: { show: { ...ALL, crown: 0, slabs: 0 }, hi: ['beams', 'columns', 'walls'], cam: [34, 10, 165, 31], lean: 7 },
  ground:  { show: ALL, hi: ['mat', 'piles'], cam: [40, 5, 200, 20], ground: 0 },
};

let renderer;
try {
  renderer = new THREE.WebGLRenderer({ canvas, antialias: true, alpha: true });
} catch {
  stage.classList.add('no-webgl'); // CSS shows the still image instead
}
if (renderer) start();

function start() {
  renderer.shadowMap.enabled = true;
  renderer.shadowMap.type = THREE.PCFSoftShadowMap;
  const scene = new THREE.Scene();
  const camera = new THREE.PerspectiveCamera(26, 1, 10, 600);

  scene.add(new THREE.HemisphereLight('#ffffff', '#8d948f', 2.1));
  const sun = new THREE.DirectionalLight('#fff6e4', 2.6);
  sun.position.set(-50, 90, 75);
  sun.castShadow = true;
  sun.shadow.mapSize.set(2048, 2048);
  Object.assign(sun.shadow.camera, { left: -75, right: 75, top: 75, bottom: -75, near: 1, far: 260 });
  sun.shadow.normalBias = 0.25;
  scene.add(sun);

  const ground = new THREE.Mesh(new THREE.PlaneGeometry(900, 900),
    new THREE.MeshBasicMaterial({ color: GROUND, transparent: true, opacity: 0 }));
  ground.rotation.x = -Math.PI / 2;
  const shade = new THREE.Mesh(ground.geometry, new THREE.ShadowMaterial({ opacity: 0.2 }));
  shade.rotation.x = ground.rotation.x;
  shade.position.y = 0.05;
  shade.receiveShadow = true;
  scene.add(ground, shade);

  // ---- Members ----
  const sway = { value: new THREE.Vector2() }; // shared: how far the roof is displaced, in metres
  const groups = {};

  // Assembly and sway both run in the vertex shader. `lift` drops a member in from above.
  function patch(mat, build, lift) {
    mat.onBeforeCompile = (s) => {
      s.uniforms.uBuild = build;
      s.uniforms.uSway = sway;
      const bend = (v) => `
        ${v}.y += (1.0 - k) * ${lift.toFixed(1)};
        float h_${v} = clamp(${v}.y / ${TOP.toFixed(1)}, 0.0, 1.2);
        ${v}.xz += uSway * h_${v} * h_${v} * (3.0 - h_${v}) * 0.5;`;
      s.vertexShader = s.vertexShader
        .replace('#include <common>', `#include <common>
          attribute float aT; uniform float uBuild; uniform vec2 uSway;`)
        .replace('#include <begin_vertex>', `#include <begin_vertex>
          float k = smoothstep(aT, aT + 0.2, uBuild * 1.2);
          ${lift ? 'transformed.xz *= k; transformed.y *= step(0.001, k);' : 'transformed.y *= k; transformed.xz *= step(0.001, k);'}`)
        .replace('#include <project_vertex>', THREE.ShaderChunk.project_vertex
          .replace('mvPosition = modelViewMatrix', bend('mvPosition') + '\nmvPosition = modelViewMatrix'))
        .replace('#include <worldpos_vertex>', THREE.ShaderChunk.worldpos_vertex
          .replace('worldPosition = modelMatrix', bend('worldPosition') + '\nworldPosition = modelMatrix'));
    };
    mat.customProgramCacheKey = () => 'member' + lift;
    return mat;
  }

  // boxes: [x, baseY, z, width, height, depth, start 0..1, tilt?]
  function member(name, color, boxes, lift = 0) {
    const geo = new THREE.BoxGeometry(1, 1, 1).translate(0, 0.5, 0);
    geo.setAttribute('aT', new THREE.InstancedBufferAttribute(new Float32Array(boxes.map((b) => b[6])), 1));
    const build = { value: 0 };
    const mat = patch(new THREE.MeshLambertMaterial({ color }), build, lift);
    const mesh = new THREE.InstancedMesh(geo, mat, boxes.length);
    const o = new THREE.Object3D();
    boxes.forEach(([x, y, z, w, h, d, , tilt], i) => {
      o.position.set(x, y, z);
      o.scale.set(w, h, d);
      o.rotation.set(tilt?.[0] || 0, 0, tilt?.[1] || 0);
      o.updateMatrix();
      mesh.setMatrixAt(i, o.matrix);
    });
    mesh.castShadow = mesh.receiveShadow = true;
    mesh.frustumCulled = false;
    mesh.customDepthMaterial = patch(new THREE.MeshDepthMaterial({ depthPacking: THREE.RGBADepthPacking }), build, lift);
    scene.add(mesh);
    groups[name] = { build, mat, base: new THREE.Color(color), target: 0, delay: 0 };
  }

  const inCore = (x, z) => x === 0 && Math.abs(z) === 3;
  const columns = [], beams = [], slabs = [], walls = [], piles = [], crown = [];
  for (let f = 0; f < FLOORS; f++) {
    const y = f * STOREY, t = f / FLOORS, low = f < PODIUM;
    const xs = low ? [-18, ...XS, 18] : XS, zs = low ? [...ZS, 15] : ZS;
    const x0 = xs[0], x1 = xs.at(-1), z0 = zs[0], z1 = zs.at(-1);
    for (const x of xs) for (const z of zs) if (!inCore(x, z)) columns.push([x, y, z, 0.95, STOREY, 0.95, t]);
    const by = y + STOREY - 0.85, cx = (x0 + x1) / 2, cz = (z0 + z1) / 2;
    for (const z of zs) beams.push([cx, by, z, x1 - x0 + 0.5, 0.65, 0.45, t]);
    for (const x of xs) beams.push([x, by, cz, 0.45, 0.65, z1 - z0 + 0.5, t]);
    slabs.push([cx, y + STOREY - 0.22, cz, x1 - x0 + 2.6, 0.3, z1 - z0 + 2.6, t]);
    for (const s of [-1, 1]) {
      walls.push([0, y, s * 3, 7, STOREY, 0.55, t]);
      walls.push([s * 3.2, y, 0, 0.55, STOREY, 6, t]);
    }
  }
  for (let x = -18; x <= 18; x += 6) for (let z = -9; z <= 15; z += 6) piles.push([x, -24, z, 1.5, 21.5, 1.5, (x + 18) / 50]);

  // Steel crown: posts, two ring beams and bracing
  const CH = 6;
  for (const x of XS) for (const z of [-9, 9]) crown.push([x, TOP, z, 0.4, CH, 0.4, 0]);
  for (const x of [-12, 12]) for (const z of [-3, 3]) crown.push([x, TOP, z, 0.4, CH, 0.4, 0]);
  for (const y of [TOP + CH / 2, TOP + CH - 0.4]) {
    for (const z of [-9, 9]) crown.push([0, y, z, 24.4, 0.4, 0.4, 0.4]);
    for (const x of [-12, 12]) crown.push([x, y, 0, 0.4, 0.4, 18.4, 0.4]);
  }
  const diag = Math.hypot(6, CH), a = Math.atan2(6, CH);
  for (const z of [-9, 9]) [-12, -6, 6, 12].forEach((x) => crown.push([x, TOP, z, 0.22, diag, 0.22, 0.7, [0, x < 0 ? -a : a]]));

  member('piles', '#8b938e', piles);
  member('mat', '#a3aaa5', [[0, -2.6, 3, 41, 2.5, 29, 0]]);
  member('columns', '#a9b0ab', columns);
  member('walls', '#7b8580', walls);
  member('beams', '#bcc2bd', beams, 7);
  member('slabs', '#eef0ec', slabs, 9);
  member('crown', '#26302d', crown);

  // Wind arrows for the wind and earthquake chapter: longer with height, as wind pressure is.
  const arrows = new THREE.Group();
  const ink = new THREE.MeshBasicMaterial({ color: '#1d2422', transparent: true, opacity: 0 });
  for (let i = 0; i < 6; i++) {
    const len = 5 + i * 1.6, y = 14 + i * 9.6;
    const shaft = new THREE.Mesh(new THREE.BoxGeometry(len, 0.45, 0.45), ink);
    shaft.position.set(-20.5 - len / 2, y, 0);
    const head = new THREE.Mesh(new THREE.ConeGeometry(1.2, 3, 16), ink);
    head.rotation.z = -Math.PI / 2;
    head.position.set(-19, y, 0);
    arrows.add(shaft, head);
  }
  scene.add(arrows);

  // ---- State ----
  let view = VIEWS.hero, current = 'hero';
  const cam = [...VIEWS.hero.cam];
  let x = 0, v = 0, drag = null, groundNow = 0, groundDelay = 0, nudgeAt = 0;
  let last = 0, raf = 0, onScreen = true;

  function setView(name, delays) {
    view = VIEWS[name];
    current = name;
    for (const g in groups) {
      groups[g].target = view.show[g];
      groups[g].delay = delays?.[g] || 0;
    }
    groundDelay = delays?.ground || 0;
    wake();
  }

  function frame(now) {
    raf = 0;
    const dt = Math.min((now - last) / 1000 || 0.016, 0.04);
    last = now;
    const jump = still.matches;
    let busy = false;
    const ease = (from, to, rate) => {
      if (jump || Math.abs(to - from) < 0.0015) return to;
      busy = true;
      return from + (to - from) * (1 - Math.exp(-rate * dt));
    };

    for (const name in groups) {
      const g = groups[name];
      if (g.delay > 0 && !jump) { g.delay -= dt; busy = true; }
      else {
        const gap = g.target - g.build.value, stepSize = dt / (g.target ? 2.1 : 1.1);
        if (jump || Math.abs(gap) <= stepSize) g.build.value = g.target;
        else { g.build.value += Math.sign(gap) * stepSize; busy = true; }
      }
      const goal = view.hi?.includes(name) ? HIGHLIGHT : g.base, c = g.mat.color;
      c.setRGB(ease(c.r, goal.r, 5), ease(c.g, goal.g, 5), ease(c.b, goal.b, 5));
    }

    if (groundDelay > 0 && !jump) { groundDelay -= dt; busy = true; }
    else groundNow = ease(groundNow, view.ground ?? 1, 3);
    ground.material.opacity = groundNow;
    ground.visible = groundNow > 0.01;

    // The building is a lightly damped spring: pushed, it swings and comes back to rest.
    const rest = drag ? drag.pull : view.lean || 0;
    if (nudgeAt && now > nudgeAt) { nudgeAt = 0; v += 14; }
    if (nudgeAt) busy = true;
    if (jump) { x = rest; v = 0; }
    else {
      const w = 4.6, zeta = drag ? 0.6 : 0.09;
      for (let i = 0; i < 4; i++) {
        v += (w * w * (rest - x) - 2 * zeta * w * v) * dt / 4;
        x += v * dt / 4;
      }
      if (Math.abs(v) > 0.02 || Math.abs(x - rest) > 0.01) busy = true; else { x = rest; v = 0; }
    }

    const narrow = stage.clientWidth < 800;
    view.cam.forEach((to, i) => { cam[i] = ease(cam[i], to, 2.4); });
    const az = THREE.MathUtils.degToRad(cam[0]), el = THREE.MathUtils.degToRad(cam[1]);
    const r = cam[2] * (narrow ? view.phone || 2 : 1.27);
    camera.position.set(Math.sin(az) * Math.cos(el) * r, cam[3] + Math.sin(el) * r, Math.cos(az) * Math.cos(el) * r);
    camera.lookAt(0, cam[3], 0);
    sway.value.set(Math.cos(az) * x, -Math.sin(az) * x); // always along the screen's horizontal
    arrows.rotation.y = az;
    ink.opacity = ease(ink.opacity, view.lean ? 1 : 0, 4);
    arrows.visible = ink.opacity > 0.01;

    renderer.render(scene, camera);
    stage.classList.add('ready');
    if (busy) wake();
  }
  function wake() {
    if (raf || !onScreen) return;
    if (performance.now() - last > 100) last = performance.now();
    raf = requestAnimationFrame(frame);
  }

  function resize() {
    const w = stage.clientWidth, h = stage.clientHeight, narrow = w < 800;
    renderer.setPixelRatio(Math.min(devicePixelRatio, 2));
    renderer.setSize(w, h, false);
    camera.aspect = w / h;
    // Text sits left on wide screens and at the bottom on phones; the tower takes the rest.
    camera.setViewOffset(w, h, narrow ? 0 : -w * 0.22, narrow ? h * 0.165 : -h * 0.045, w, h);
    camera.updateProjectionMatrix();
    wake();
  }
  new ResizeObserver(resize).observe(stage);
  new IntersectionObserver(([e]) => { onScreen = e.isIntersecting; wake(); }).observe(stage);

  // ---- Scroll chapters ----
  const chapters = new IntersectionObserver((entries) => {
    for (const e of entries) {
      if (e.isIntersecting && e.target.dataset.step !== current) setView(e.target.dataset.step);
    }
  }, { rootMargin: '-50% 0px -49% 0px' });
  steps.forEach((s) => chapters.observe(s));

  // ---- Push the tower ----
  canvas.addEventListener('pointerdown', (e) => {
    drag = { from: e.clientX, pull: x };
    canvas.setPointerCapture(e.pointerId);
  });
  canvas.addEventListener('pointermove', (e) => {
    if (!drag) return;
    drag.pull = THREE.MathUtils.clamp((e.clientX - drag.from) * 0.07, -13, 13);
    wake();
  });
  for (const type of ['pointerup', 'pointercancel']) canvas.addEventListener(type, () => { drag = null; wake(); });
  const push = document.getElementById('pushTower');
  if (still.matches) push.hidden = true;
  push.addEventListener('click', () => { v += 38; wake(); });

  // ---- Opening: piles, mat, then the frame climbs ----
  resize();
  if (scrollY < innerHeight / 2) {
    setView('hero', { mat: 0.5, ground: 1.1, columns: 0.9, walls: 0.8, beams: 1.05, slabs: 1.2, crown: 3.1 });
    nudgeAt = performance.now() + 5200;
  } else setView('hero');
}
