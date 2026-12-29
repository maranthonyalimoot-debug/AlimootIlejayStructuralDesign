// Slides through the design tool pictures while they are on screen.
// Any touch, key or button from the visitor stops the automatic part.
(() => {
  const strip = document.getElementById('toolSlides');
  if (!strip) return;
  const slides = [...strip.children];
  const [nav, count, play, prev, next] = ['toolNav', 'toolCount', 'toolPlay', 'toolPrev', 'toolNext'].map((id) => document.getElementById(id));
  const still = matchMedia('(prefers-reduced-motion: reduce)').matches;
  const step = () => slides[1].offsetLeft - slides[0].offsetLeft;
  const index = () => Math.round(strip.scrollLeft / step());
  const go = (i) => strip.scrollTo({ left: i * step(), behavior: still ? 'auto' : 'smooth' });

  let playing = !still, visible = false, timer = 0;
  function update() {
    const i = index();
    count.textContent = `${i + 1} of ${slides.length}`;
    prev.disabled = i === 0;
    next.disabled = i === slides.length - 1;
    clearTimeout(timer);
    if (playing && visible) timer = setTimeout(() => go((i + 1) % slides.length), 5500);
  }
  function setPlaying(on) {
    playing = on;
    play.textContent = on ? 'Pause' : 'Play';
    update();
  }

  nav.hidden = false;
  play.hidden = still;
  play.addEventListener('click', () => setPlaying(!playing));
  prev.addEventListener('click', () => { setPlaying(false); go(index() - 1); });
  next.addEventListener('click', () => { setPlaying(false); go(index() + 1); });
  for (const type of ['pointerdown', 'wheel', 'keydown']) {
    strip.addEventListener(type, (e) => {
      if (type === 'wheel' && Math.abs(e.deltaX) <= Math.abs(e.deltaY)) return; // scrolling past, not sideways
      if (type === 'keydown' && !e.key.startsWith('Arrow')) return;
      setPlaying(false);
    }, { passive: true });
  }
  strip.addEventListener('scroll', update, { passive: true });
  addEventListener('resize', update);
  new IntersectionObserver(([e]) => { visible = e.isIntersecting; update(); }, { threshold: 0.6 }).observe(strip);
  update();
})();
