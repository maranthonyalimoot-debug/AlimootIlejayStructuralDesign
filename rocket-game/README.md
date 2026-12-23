# Theo's rocket

A rocket game for a pre-kindergarten child. Theo, a cartoon astronaut, wants to visit the star. Pick an engine, stack fuel tanks, press the big red button.

Nothing needs reading: instructions are spoken, and the next thing to press hops. A rocket that fails is never a crash. It either won't lift (needs a bigger engine) or floats home by parachute (needs more fuel).

- **Play:** open `index.html` in a browser. There is no build step.
- **Test:** `node --test` in this folder.
- **Tune:** the constants at the top of `js/physics.js`.
- `js/draw.js` is the artwork, `js/sound.js` the voice and effects, `js/game.js` the rules and input.

It is separate from the company website and is not deployed with it. The font is Baloo 2 (licence in `fonts/OFL.txt`).
