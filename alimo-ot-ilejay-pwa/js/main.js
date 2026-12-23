// ---- Service worker registration ----
if ('serviceWorker' in navigator) {
  window.addEventListener('load', () => navigator.serviceWorker.register('/sw.js').catch(() => {}));
}

// ---- Mobile menu ----
const menuToggle = document.getElementById('menuToggle');
const siteNav = document.getElementById('siteNav');
const setMenu = (open) => {
  siteNav.classList.toggle('open', open);
  menuToggle.setAttribute('aria-expanded', open);
  menuToggle.textContent = open ? 'Close' : 'Menu';
};
menuToggle.addEventListener('click', () => setMenu(!siteNav.classList.contains('open')));
siteNav.addEventListener('click', (e) => { if (e.target.closest('a')) setMenu(false); });
document.addEventListener('keydown', (e) => { if (e.key === 'Escape') setMenu(false); });

// ---- Footer year ----
document.getElementById('year').textContent = new Date().getFullYear();

// ---- Contact form: step-by-step wizard, submits to Supabase `inquiries` ----
(() => {
  const form = document.getElementById('contactForm');
  if (!form) return;

  const steps = Array.from(form.querySelectorAll('.form-section'));
  const progressFill = document.getElementById('wizardProgressFill');
  const stepLabel = document.getElementById('wizardStepLabel');
  const backBtn = document.getElementById('formBack');
  const nextBtn = document.getElementById('formNext');
  const submitBtn = document.getElementById('formSubmit');
  let current = 0;

  const status = document.getElementById('formStatus');
  function showStatus(text, isError) {
    status.textContent = text;
    status.classList.toggle('is-error', !!isError);
    status.hidden = !text;
    if (text) status.focus({ preventScroll: true });
  }

  function showStep(i) {
    steps.forEach((step, idx) => step.classList.toggle('active', idx === i));
    // Set explicit values (not '') so these always win over the CSS default
    // of display:none — clearing to '' just falls back to the stylesheet.
    backBtn.style.display = i === 0 ? 'none' : 'inline-flex';
    nextBtn.style.display = i === steps.length - 1 ? 'none' : 'inline-flex';
    submitBtn.style.display = i === steps.length - 1 ? 'inline-flex' : 'none';
    progressFill.style.width = `${((i + 1) / steps.length) * 100}%`;
    stepLabel.textContent = `Step ${i + 1} of ${steps.length}`;
  }

  function stepIsValid(i) {
    const requiredFields = steps[i].querySelectorAll('[required]');
    for (const field of requiredFields) {
      if (!field.checkValidity()) {
        field.reportValidity();
        return false;
      }
    }
    return true;
  }

  // Only when the visitor changes step: bring the form's top back if it scrolled off,
  // and put focus in the new step.
  function goTo(i) {
    current = Math.max(0, Math.min(i, steps.length - 1));
    showStatus('');
    showStep(current);
    if (form.getBoundingClientRect().top < 0) form.scrollIntoView({ block: 'start' });
    steps[current].querySelector('.field:not(.field-hp) :is(input, select, textarea)')?.focus({ preventScroll: true });
  }

  // Enter in a text field should move on, not submit a half-finished form.
  form.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && e.target.tagName === 'INPUT' && current < steps.length - 1) {
      e.preventDefault();
      nextBtn.click();
    }
  });

  nextBtn.addEventListener('click', () => {
    if (!stepIsValid(current)) return;
    goTo(current + 1);
  });

  backBtn.addEventListener('click', () => {
    goTo(current - 1);
  });

  showStep(current);

  // ---- Scope of Work: show what's included when a service is picked ----
  const scopeSelect = document.getElementById('scope');
  const scopeNote = document.getElementById('scopeNote');
  const scopeDeliverables = {
    'Structural Design and Analysis (Schematic to Construction Drawings)':
      'Includes: structural system design from schematic layout through complete construction drawings — structural analysis, member sizing, foundation design, and signed & sealed structural plans ready for permitting and construction.',
    'Structural Design and Analysis Review (New Project)':
      'Includes: independent review of a structural design and analysis already prepared for your project — checking code compliance, structural adequacy, and coordination issues, with a written report of findings and recommendations.',
  };
  if (scopeSelect && scopeNote) {
    scopeSelect.addEventListener('change', () => {
      scopeNote.textContent = scopeDeliverables[scopeSelect.value] || '';
    });
  }

  // ---- Allied plans (architectural/electrical/plumbing): only relevant when
  // the client isn't the architect themselves — otherwise they're covering it ----
  const roleSelect = document.getElementById('role');
  const alliedPlansGroup = document.getElementById('alliedPlansGroup');

  function updateAlliedPlansVisibility() {
    if (!roleSelect || !alliedPlansGroup) return;
    alliedPlansGroup.hidden = roleSelect.value === '' || roleSelect.value === 'Architect';
    // Hidden required fields would fail validation with no visible message, leaving
    // Next and Send doing nothing. Disabled fields are skipped and not submitted.
    alliedPlansGroup.querySelectorAll('select, input').forEach((el) => { el.disabled = alliedPlansGroup.hidden; });
  }
  if (roleSelect) roleSelect.addEventListener('change', updateAlliedPlansVisibility);
  updateAlliedPlansVisibility();

  // For each plan type, only ask who prepared it once they say plans are ready.
  function wirePlanNameToggle(planSelectId, nameFieldId, nameInputId) {
    const planSelect = document.getElementById(planSelectId);
    const nameField = document.getElementById(nameFieldId);
    const nameInput = document.getElementById(nameInputId);
    if (!planSelect || !nameField) return;
    planSelect.addEventListener('change', () => {
      const showName = planSelect.value === 'Plans are ready';
      nameField.hidden = !showName;
      if (!showName && nameInput) nameInput.value = '';
    });
  }
  wirePlanNameToggle('archPlans', 'archNameField', 'archName');
  wirePlanNameToggle('electricalPlans', 'electricalNameField', 'electricalName');
  wirePlanNameToggle('plumbingPlans', 'plumbingNameField', 'plumbingName');

  // Auto-summary: list which plans they want coordinated via partner
  // professionals, built from whichever discipline(s) are "Need this arranged".
  const coordinationSummary = document.getElementById('coordinationSummary');
  const planFields = [
    { select: 'archPlans', label: 'Architectural Plans', kind: 'architect' },
    { select: 'electricalPlans', label: 'Electrical Plans', kind: 'engineer' },
    { select: 'plumbingPlans', label: 'Plumbing Plans', kind: 'engineer' },
  ];
  function updateCoordinationSummary() {
    if (!coordinationSummary) return;
    const needed = planFields.filter((p) => document.getElementById(p.select)?.value === 'Need this arranged');
    if (!needed.length) {
      coordinationSummary.textContent = '';
      return;
    }
    const needsArchitect = needed.some((p) => p.kind === 'architect');
    const needsEngineer = needed.some((p) => p.kind === 'engineer');
    // Only name the professional(s) actually needed — no mention of an
    // architect if it's just Electrical/Plumbing that need arranging.
    let professionals;
    if (needsArchitect && needsEngineer) professionals = 'partner architect and engineers';
    else if (needsArchitect) professionals = 'partner architect';
    else professionals = 'partner engineers';
    const neededLabels = needed.map((p) => p.label);
    coordinationSummary.textContent = `We'll also coordinate: ${neededLabels.join(', ')} — through our ${professionals}.`;
  }
  planFields.forEach((p) => {
    const el = document.getElementById(p.select);
    if (el) el.addEventListener('change', updateCoordinationSummary);
  });

  // ---- "How did you hear about us?": ask who referred them, only if relevant ----
  const sourceSelect = document.getElementById('source');
  const referrerField = document.getElementById('referrerField');
  const referrerInput = document.getElementById('referrer');
  if (sourceSelect && referrerField) {
    sourceSelect.addEventListener('change', () => {
      const showReferrer = sourceSelect.value === 'Referral';
      referrerField.hidden = !showReferrer;
      if (!showReferrer && referrerInput) referrerInput.value = '';
    });
  }

  // Wizard field name -> `inquiries` column. Anything not listed here
  // (notably the honeypot) is deliberately left out of the row we insert.
  const FIELD_TO_COLUMN = {
    fname: 'first_name', lname: 'last_name', email: 'email', phone: 'phone',
    company: 'company', role: 'role',
    pname: 'project_name', plocation: 'project_location',
    ptype: 'structural_system', stype: 'structure_type',
    storeys: 'storeys', floorarea: 'floor_area',
    scope: 'scope', geotech: 'geotech',
    archPlans: 'arch_plans', archName: 'arch_name',
    electricalPlans: 'electrical_plans', electricalName: 'electrical_name',
    plumbingPlans: 'plumbing_plans', plumbingName: 'plumbing_name',
    startdate: 'start_date', drawingsdate: 'drawings_date',
    msg: 'notes', source: 'source', referrer: 'referrer',
  };
  const NUMERIC_COLUMNS = new Set(['storeys', 'floor_area']);

  function inquiryRowFromForm(formData) {
    const row = {};
    for (const [field, column] of Object.entries(FIELD_TO_COLUMN)) {
      const value = (formData.get(field) || '').toString().trim();
      if (!value) continue; // omit empty optional fields rather than storing ''
      row[column] = NUMERIC_COLUMNS.has(column) ? Number(value) : value;
    }
    return row;
  }

  function resetWizard() {
    form.reset();
    if (scopeNote) scopeNote.textContent = '';
    if (referrerField) referrerField.hidden = true;
    updateAlliedPlansVisibility();
    document.getElementById('archNameField').hidden = true;
    document.getElementById('electricalNameField').hidden = true;
    document.getElementById('plumbingNameField').hidden = true;
    if (coordinationSummary) coordinationSummary.textContent = '';
    current = 0;
    showStep(current);
  }

  const THANKS = 'Inquiry sent. We\u2019ll follow up within one business day.';

  form.addEventListener('submit', async (e) => {
    e.preventDefault();
    const formData = new FormData(form);

    // Honeypot: real visitors never see or reach this field. If it's filled,
    // silently pretend to succeed instead of alerting a bot to the filter.
    if ((formData.get('companyWebsite') || '').toString().trim()) {
      resetWizard();
      showStatus(THANKS);
      return;
    }

    submitBtn.disabled = true;
    try {
      const { error } = await sb.from('inquiries').insert(inquiryRowFromForm(formData));
      if (error) throw error;
      resetWizard();
      showStatus(THANKS);
    } catch (err) {
      showStatus('Your inquiry was not sent. Check your connection and try again, or email maranthonyalimoot@gmail.com.', true);
    } finally {
      submitBtn.disabled = false;
    }
  });
})();

// ---- Portfolio data + rendering ----
// Photo credits: developer/project marketing photos, used for portfolio reference only.
const PROJECTS = [
  {name:"Park Central Towers", dev:"Ayala Land Premier", photo:"assets/buildings/PCT.jpg", size:[850,646], creditUrl:"https://www.ayalalandpremier.com/properties/park-central-towers"},
  {name:"Sentria Storeys Vermosa", dev:"Avida Land", photo:"assets/buildings/Vermosa.jpg", size:[1200,864], creditUrl:"https://www.avidaland.com/properties/sentria-storeys-vermosa"},
  {name:"The Heights Katipunan", dev:"Avida Land", photo:"assets/buildings/TheHeights.jpg", size:[1383,864], creditUrl:"https://peopleasia.ph/avida-lands-the-heights-to-rise-in-katipunan/"},
  {name:"The East Village at Davao Global Township", dev:"Cebu Land Inc.", photo:"assets/buildings/DGT.jpg", size:[761,864], creditUrl:"https://www.dgt.com.ph/the-east-village/"},
  {name:"Bauhinia Tower", dev:"Shang Properties", photo:"assets/buildings/Bauhinia.jpg", size:[726,864], creditUrl:"https://shangpropertiesinternationalsales.com"},
  {name:"Parklinks South Tower", dev:"Ayala Land Premier", photo:"assets/buildings/PST.jpg", size:[1600,775], creditUrl:"https://www.ayalalandpremier.com/properties/parklinks-north-and-south-towers"},
  {name:"Park McKinley West", dev:"Megaworld", photo:"assets/buildings/ParkMcKinley.jpg", size:[1057,864], creditUrl:"https://www.ayalalandpremier.com/properties/park-central-towers"},
  {name:"Parklinks Retail", dev:"Ayala Land Premier", photo:"assets/buildings/ParklinksRetail.jpg", size:[1600,860], creditUrl:"https://ayalaland.com/blog/parklinks-mall-to-open-in-2027"},
  {name:"Banyan Tree Residences Manila Bay", dev:"Federal Land", photo:"assets/buildings/BanyanTree.jpg", size:[1510,864], creditUrl:"https://www.banyantree-manilabay.com/"},
  {name:"La Cassia Residences", dev:"Megaworld", photo:"assets/buildings/LaCassia.jpg", size:[1226,864], creditUrl:"https://megaworldprojectsph.com/la-cassia-residences/"},
  {name:"Zadia Tower 4", dev:"Greenfield Development Corp.", photo:"assets/buildings/Zadia.jpg", size:[1000,688], creditUrl:"https://www.ayalalandpremier.com/properties/parklinks-north-and-south-towers"},
];

const grid = document.getElementById('projectGrid');

function creditLabel(url){
  try { return new URL(url).hostname.replace(/^www\./, ''); }
  catch { return url; }
}

grid.innerHTML = PROJECTS.map(p => `
  <figure>
    <img src="${p.photo}" alt="${p.name}" width="${p.size[0]}" height="${p.size[1]}" style="aspect-ratio:${p.size[0]}/${p.size[1]}" loading="lazy">
    <figcaption>
      <h3>${p.name}</h3>
      <p>${p.dev}</p>
      <a href="${p.creditUrl}" target="_blank" rel="noopener noreferrer">Photo: ${creditLabel(p.creditUrl)}</a>
    </figcaption>
  </figure>`).join('');

// Previous / Next step one project at a time; swiping and the arrow keys work natively.
const calm = matchMedia('(prefers-reduced-motion: reduce)');
function stepProjects(dir) {
  const inset = parseFloat(getComputedStyle(grid).scrollPaddingLeft) || 0;
  const stops = [...grid.children].map(el => el.offsetLeft - grid.offsetLeft - inset);
  const here = grid.scrollLeft;
  const next = dir > 0 ? stops.find(s => s > here + 8) : stops.filter(s => s < here - 8).pop();
  grid.scrollTo({ left: next ?? (dir > 0 ? grid.scrollWidth : 0), behavior: calm.matches ? 'auto' : 'smooth' });
}
const prevBtn = document.getElementById('stripPrev'), nextProject = document.getElementById('stripNext');
prevBtn.addEventListener('click', () => stepProjects(-1));
nextProject.addEventListener('click', () => stepProjects(1));
function stripEnds() {
  prevBtn.disabled = grid.scrollLeft < 4;
  nextProject.disabled = grid.scrollLeft > grid.scrollWidth - grid.clientWidth - 4;
}
grid.addEventListener('scroll', stripEnds, { passive: true });
new ResizeObserver(stripEnds).observe(grid);
