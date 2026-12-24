# Theo's rocket

A rocket game for a pre-kindergarten child. Theo, a cartoon astronaut, wants to visit the star. Pick an engine, stack fuel tanks, press the big red button.

In mission 2 the capsule lands on the Moon: hold the button to slow down, then jump for three stars. Landing too fast only bounces.

In mission 3 the rocket follows a finger to Mars: catch five fuel tanks and go around the rocks. After two misses the next tank comes straight to the rocket, so the trip always ends.

In mission 4 the child matches a square, a square, a triangle and a circle to build a Moon house. A moonquake makes the square frames lean; two X braces turn them into triangles, and the next quake barely moves them.

Mission 5 is a shape workshop: choose one of eight things, find each shape, and watch it come to life. To add another thing to build, add its pieces to `PLANS` in `js/shapes.js`. The ninth tile is free building (`js/free.js`): drag shapes anywhere, tap one to change its colour, drop it back on the shapes to put it away.

Mission 6 is a number game (`js/numbers.js`): touch things to count them, then find the number. Five right answers fuel and launch the rocket. It counts to 5, then to 7, then to 10, as the game is finished again.

Nothing needs reading: instructions are spoken, and the next thing to press hops. A rocket that fails is never a crash. It either won't lift (needs a bigger engine) or floats home by parachute (needs more fuel).

- **Play:** open `index.html` in a browser. There is no build step.
- **Test:** `node --test` in this folder.
- **Tune:** the constants at the top of `js/physics.js`.
- `js/draw.js` is the artwork, `js/sound.js` the voice and effects, `js/moon.js` mission 2, `js/mars.js` mission 3, `js/house.js` mission 4, `js/shapes.js` mission 5, `js/game.js` mission 1 and input.

**Pilot photo:** put a 432 x 444 picture at `photo/face.jpg` to show it in the rocket's window. That folder is ignored by git because this repository is public. Without it, a cartoon astronaut rides instead.

It is separate from the company website and is not deployed with it. The font is Baloo 2 (licence in `fonts/OFL.txt`).
