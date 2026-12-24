// Rocket physics, with no drawing in it. Simplified but honest: thrust, weight,
// drag, and a rocket that gets lighter as it burns fuel.
// Weights are in "blocks": one full fuel tank weighs about 1.
(function (root) {
  const G = 9.81;
  const EXHAUST = 230;   // m/s, how far each bit of fuel pushes the rocket
  const DRAG = 0.00006;
  const CABIN = 1;       // cabin, nose and fins
  const TANK = { shell: 0.2, fuel: 0.8 };
  const MAX_TANKS = 5;
  const GOAL = 600;      // metres to the star
  const PAD_LIMIT = 2.4; // seconds of trying before an overloaded engine gives up

  // lift: the heaviest rocket this engine can raise.
  const ENGINES = [
    { id: 'small', weight: 0.2, lift: 2.9 },
    { id: 'medium', weight: 0.4, lift: 5.9 },
    { id: 'big', weight: 0.7, lift: 9.5 },
  ];

  function create(engine, tanks) {
    return { engine: ENGINES[engine], tanks, fuel: tanks * TANK.fuel, alt: 0, v: 0, t: 0, status: 'flying' };
  }

  function weight(s) {
    return CABIN + s.engine.weight + s.tanks * TANK.shell + s.fuel;
  }

  // status becomes 'star', 'heavy' (never left the pad) or 'empty' (stopped climbing).
  function step(s, dt) {
    if (s.status !== 'flying') return s;
    s.t += dt;
    const thrust = s.fuel > 0 ? s.engine.lift * G : 0;
    const m = weight(s);
    s.fuel = Math.max(0, s.fuel - (thrust / EXHAUST) * dt);
    s.v += (thrust / m - G - (DRAG * s.v * Math.abs(s.v)) / m) * dt;
    if (s.alt <= 0 && s.v < 0) s.v = 0;
    s.alt = Math.max(0, s.alt + s.v * dt);
    if (s.alt >= GOAL) s.status = 'star';
    else if (s.alt === 0 && s.t > PAD_LIMIT) s.status = 'heavy';
    else if (s.alt > 0 && s.v <= 0) s.status = 'empty';
    return s;
  }

  function fly(engine, tanks) {
    const s = create(engine, tanks);
    while (s.status === 'flying') step(s, 1 / 120);
    return s;
  }

  // ---- The Moon ----
  const MOON_G = 1.62;      // real lunar gravity, a sixth of Earth's
  const LANDER_START = 70;  // metres up
  const SAFE_SPEED = 6.5;   // m/s, anything faster bounces
  const HOVER_SPEED = 5;    // holding the button settles at this gentle fall
  const PUSH = 5;           // m/s of slowing for each second of engine

  const createLander = () => ({ alt: LANDER_START, v: -7, landed: false });

  // Returns 'bounce' or 'landed' when the lander touches down, otherwise null.
  // The engine only slows the fall, so a child who never lets go still arrives.
  // Each bounce loses speed, so a child who never presses arrives too.
  function stepLander(s, burning, dt) {
    if (s.landed) return null;
    if (burning && s.v < -HOVER_SPEED) s.v = Math.min(-HOVER_SPEED, s.v + PUSH * dt);
    else if (!burning || s.v > -HOVER_SPEED) s.v -= MOON_G * dt;
    s.alt += s.v * dt;
    if (s.alt > 0) return null;
    s.alt = 0;
    if (s.v < -SAFE_SPEED) { s.v *= -0.5; return 'bounce'; }
    s.v = 0;
    s.landed = true;
    return 'landed';
  }

  const api = { ENGINES, MAX_TANKS, GOAL, create, step, weight, fly, LANDER_START, SAFE_SPEED, createLander, stepLander };
  if (typeof module !== 'undefined') module.exports = api;
  else root.Physics = api;
})(globalThis);
