// מצב טרמינל: עיצוב, אפקטים וצלילים. לא משנה שום חישוב או נתון באפליקציה.
{
'use strict';
const KEY = 'budget.term';
const get = () => { try { return localStorage.getItem(KEY) === '1'; } catch (e) { return false; } };
const set = v => { try { localStorage.setItem(KEY, v ? '1' : '0'); } catch (e) {} };
const meta = document.querySelector('meta[name=theme-color]');
let ac = null, on = get();

const audio = () => { if (!ac) { try { ac = new (window.AudioContext || window.webkitAudioContext)(); } catch (e) {} } if (ac && ac.state === 'suspended') ac.resume(); return ac; };
function beep(f, d = .04, type = 'square', v = .045, when = 0) {
  if (!on) return; const c = audio(); if (!c) return;
  const o = c.createOscillator(), g = c.createGain(), t = c.currentTime + when;
  o.type = type; o.frequency.setValueAtTime(f, t);
  g.gain.setValueAtTime(v, t); g.gain.exponentialRampToValueAtTime(.0001, t + d);
  o.connect(g).connect(c.destination); o.start(t); o.stop(t + d + .02);
}
const click = () => beep(1400 + Math.random() * 500, .018, 'square', .022);
const ok = () => { beep(660, .08); beep(990, .08, 'square', .045, .08); beep(1320, .16, 'triangle', .055, .16); };
const bad = () => { beep(220, .15, 'sawtooth', .045); beep(160, .2, 'sawtooth', .045, .12); };
function whoosh() {
  if (!on) return; const c = audio(); if (!c) return;
  const n = c.createBufferSource(), b = c.createBuffer(1, c.sampleRate * .22, c.sampleRate), d = b.getChannelData(0);
  for (let i = 0; i < d.length; i++) d[i] = (Math.random() * 2 - 1) * (1 - i / d.length) * .2;
  n.buffer = b; const f = c.createBiquadFilter(); f.type = 'bandpass'; f.frequency.value = 1800; n.connect(f).connect(c.destination); n.start();
}

function apply() {
  document.body.classList.toggle('term', on);
  if (meta) meta.content = on ? '#020604' : '#0b4f8a';
}
function glitch(el) { if (!el || !on) return; el.classList.remove('glitch'); void el.offsetWidth; el.classList.add('glitch'); }

// מספרים גדולים "נספרים" למעלה כשהמסך מתחלף
function countUp(el) {
  const txt = el.textContent, m = txt.match(/-?[\d,]+/); if (!m) return;
  const to = parseInt(m[0].replace(/,/g, ''), 10); if (!to) return;
  const t0 = performance.now();
  const tick = now => { const p = Math.min(1, (now - t0) / 700), e = 1 - Math.pow(1 - p, 3);
    el.textContent = txt.replace(m[0], Math.round(to * e).toLocaleString('he-IL')); if (p < 1) requestAnimationFrame(tick); else el.textContent = txt; };
  requestAnimationFrame(tick);
}

let lastTab = null;
function boot() {
  const b = document.createElement('div'); b.className = 'tboot';
  const lines = ['BUDGET-OS v2.7', 'mount onedrive://ניהול תקציב ' + ((window.APP_CONFIG && APP_CONFIG.year) || '') + '.xlsx ... ok', 'compute כסף נזיל ... ok', 'ready.'];
  b.innerHTML = lines.map((l, i) => `<div class="${i === lines.length - 1 ? '' : 'dim'}"></div>`).join('');
  document.body.appendChild(b);
  const rows = [...b.children]; let i = 0, j = 0;
  const step = () => {
    if (i >= rows.length) { setTimeout(() => { b.classList.add('out'); setTimeout(() => b.remove(), 320); }, 260); return; }
    rows[i].textContent = lines[i].slice(0, ++j); if (j % 3 === 0) click();
    if (j >= lines[i].length) { i++; j = 0; setTimeout(step, 90); } else setTimeout(step, 9);
  };
  step(); b.onclick = () => b.remove();
}

window.fx = {
  toggle() { on = !on; set(on); apply(); if (on) { audio(); ok(); boot(); } },
  toast(m, err) { if (!on) return; err ? bad() : ok(); glitch(document.getElementById('toast')); },
  render(tab) {
    if (!on) return;
    if (tab !== lastTab) { lastTab = tab; whoosh(); glitch(document.getElementById('screen')); document.querySelectorAll('.avail .big,#leftN').forEach(countUp); }
  }
};

// צליל הקלדה ולחיצה
document.addEventListener('pointerdown', e => { if (on && e.target.closest('button,[data-edit],.chips button')) click(); }, { passive: true });
document.addEventListener('input', e => { if (on && e.target.matches('input')) click(); });
document.addEventListener('pointerdown', () => { if (on) audio(); }, { once: true, passive: true });

apply();
if (on) boot();
}
