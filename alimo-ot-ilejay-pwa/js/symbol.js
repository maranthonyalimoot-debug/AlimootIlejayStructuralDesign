// The logo's braced frame spells the firm's name: each letter is traced along the
// frame's own members, once when it scrolls into view and again when a letter is tapped.
(() => {
  const root = document.getElementById('nameFrame');
  if (!root) return;
  const ink = root.querySelector('.nf-ink'), note = root.querySelector('.nf-note'), word = root.querySelector('.nf-word');
  const still = matchMedia('(prefers-reduced-motion: reduce)');
  const TOP = 'M0 5H88', BOTTOM = 'M0 95H88', CENTRE = 'M44 0V100';
  const LETTERS = {
    S: [['M88 5H5V50H83V95H0'], 'Three beams and two columns.'],
    T: [[TOP, CENTRE], 'The top beam on the center column.'],
    A: [['M5 100V50L44 5L83 50V100', 'M5 50H83'], 'Two braces, the middle beam and the columns below.'],
    I: [[TOP, CENTRE, BOTTOM], 'The center column between two beams.'],
    K: [['M5 0V100', 'M52.7 -5L5 50L52.7 105'], 'One full column and the two braces that meet it.'],
  };
  const NAME = 'STATIKA', DONE = note.textContent, STEP = 1050, TRACE = 720;
  let timer = 0;

  word.innerHTML = [...NAME].map((c, i) => `<button type="button" aria-label="Trace ${c}, letter ${i + 1} of ${NAME.length}">${c}</button>`).join('');
  const keys = [...word.children];

  function trace(i) {
    const [strokes, text] = LETTERS[NAME[i]];
    ink.innerHTML = strokes.map((d) => `<path d="${d}"/>`).join('');
    const paths = [...ink.children], lengths = paths.map((p) => p.getTotalLength());
    const total = lengths.reduce((a, b) => a + b, 0);
    let delay = 0;
    if (!still.matches) paths.forEach((p, n) => {
      const duration = TRACE * lengths[n] / total;
      p.style.strokeDasharray = `${lengths[n]} ${lengths[n] + 20}`;
      p.animate([{ strokeDashoffset: lengths[n] + 1 }, { strokeDashoffset: 0 }], { duration, delay, fill: 'both', easing: 'linear' });
      delay += duration;
    });
    root.classList.add('tracing');
    keys.forEach((k, n) => k.classList.toggle('on', n === i));
    note.textContent = text;
  }
  function finish() {
    root.classList.remove('tracing');
    ink.innerHTML = '';
    keys.forEach((k) => { k.classList.remove('on', 'wait'); });
    note.textContent = DONE;
  }
  function play(i = 0) {
    if (i === NAME.length) return finish();
    keys.forEach((k, n) => k.classList.toggle('wait', n > i));
    trace(i);
    timer = setTimeout(play, STEP, i + 1);
  }

  word.addEventListener('click', (e) => {
    const i = keys.indexOf(e.target);
    if (i < 0) return;
    seen.disconnect();
    clearTimeout(timer);
    keys.forEach((k) => k.classList.remove('wait'));
    note.setAttribute('aria-live', 'polite'); // only announce what the visitor asked for
    trace(i);
    timer = setTimeout(finish, 4000);
  });

  const seen = new IntersectionObserver(([entry]) => {
    if (!entry.isIntersecting) return;
    seen.disconnect();
    if (!still.matches) play();
  }, { threshold: 0.6 });
  seen.observe(root.querySelector('svg'));
})();
