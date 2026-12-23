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

  const api = { ENGINES, MAX_TANKS, GOAL, create, step, weight, fly };
  if (typeof module !== 'undefined') module.exports = api;
  else root.Physics = api;
})(globalThis);
