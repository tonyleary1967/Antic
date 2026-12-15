/* Antic web site (preview): the mobile menu, and the illustrative cash chart with its hover read-out. */
(function () {
  'use strict';
  const toggle = document.querySelector('.nav-toggle'), nav = document.querySelector('.nav');
  if (toggle && nav) toggle.addEventListener('click', () => { const open = nav.classList.toggle('open'); toggle.setAttribute('aria-expanded', open); });

  // the contact form is a preview: it doesn't send anything
  const form = document.querySelector('form.contact');
  if (form) form.addEventListener('submit', ev => {
    ev.preventDefault();
    const note = document.getElementById('form-result');
    if (note) { note.hidden = false; note.textContent = 'Thank you. This preview site doesn’t send messages yet, so nothing has been sent.'; }
  });

  // ---------- the cash chart (illustrative figures, not a real business) ----------
  const host = document.getElementById('cash-chart');
  if (!host) return;
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const series = [
    { name: 'Budget', color: 'var(--s1)', values: [140, 152, 161, 158, 170, 182, 176, 148, 121, 134, 171, 196] },
    { name: 'Forecast', color: 'var(--s2)', values: [140, 149, 155, 163, 181, 197, 193, 171, 150, 166, 205, 238] }
  ];
  const W = 520, H = 210, L = 38, R = 64, T = 10, B = 26;
  const min = 100, max = 250;
  const x = i => L + i * (W - L - R) / (months.length - 1);
  const y = v => T + (max - v) * (H - T - B) / (max - min);
  const ns = 'http://www.w3.org/2000/svg';
  const el = (tag, attrs, text) => { const e = document.createElementNS(ns, tag); for (const k in attrs) e.setAttribute(k, attrs[k]); if (text != null) e.textContent = text; return e; };
  const svg = el('svg', { viewBox: `0 0 ${W} ${H}`, role: 'img', 'aria-label': 'Illustrative month-end cash for Budget and Forecast, January to December' });
  // recessive grid and axis labels
  for (const v of [100, 150, 200, 250]) {
    svg.append(el('line', { x1: L, x2: W - R, y1: y(v), y2: y(v), stroke: '#e9edf1', 'stroke-width': 1 }));
    svg.append(el('text', { x: L - 6, y: y(v) + 4, 'text-anchor': 'end', 'font-size': 10, fill: '#6b7885' }, '£' + v + 'k'));
  }
  months.forEach((m, i) => { if (i % 2 === 0) svg.append(el('text', { x: x(i), y: H - 8, 'text-anchor': 'middle', 'font-size': 10, fill: '#6b7885' }, m)); });
  // lines, with direct labels at their ends
  for (const s of series) {
    svg.append(el('path', { d: s.values.map((v, i) => (i ? 'L' : 'M') + x(i).toFixed(1) + ' ' + y(v).toFixed(1)).join(' '), fill: 'none', stroke: s.color, 'stroke-width': 2, 'stroke-linejoin': 'round', 'stroke-linecap': 'round' }));
    const last = s.values.length - 1;
    svg.append(el('circle', { cx: x(last), cy: y(s.values[last]), r: 4, fill: s.color, stroke: '#fff', 'stroke-width': 2 }));
    svg.append(el('text', { x: x(last) + 8, y: y(s.values[last]) + 4, 'font-size': 11, 'font-weight': 600, fill: '#16212b' }, s.name));
  }
  // hover: a crosshair and the values for that month
  const cross = el('line', { y1: T, y2: H - B, stroke: '#9aa6b2', 'stroke-width': 1, 'stroke-dasharray': '3 3', opacity: 0 });
  svg.append(cross);
  const dots = series.map(s => { const d = el('circle', { r: 4, fill: s.color, stroke: '#fff', 'stroke-width': 2, opacity: 0 }); svg.append(d); return d; });
  const hit = el('rect', { x: L, y: T, width: W - L - R, height: H - T - B, fill: 'transparent' });
  svg.append(hit);
  host.append(svg);
  const tip = document.createElement('div'); tip.className = 'tip'; host.append(tip);
  function show(ev) {
    const box = svg.getBoundingClientRect();
    const px = (ev.clientX - box.left) * W / box.width;
    const i = Math.max(0, Math.min(months.length - 1, Math.round((px - L) / ((W - L - R) / (months.length - 1)))));
    cross.setAttribute('x1', x(i)); cross.setAttribute('x2', x(i)); cross.setAttribute('opacity', 1);
    series.forEach((s, k) => { dots[k].setAttribute('cx', x(i)); dots[k].setAttribute('cy', y(s.values[i])); dots[k].setAttribute('opacity', 1); });
    tip.innerHTML = `<b>${months[i]}</b>` + series.map(s => `<div><span class="sw" style="background:${s.color}"></span>${s.name} £${s.values[i]}k</div>`).join('');
    const left = x(i) * box.width / W;
    tip.style.left = Math.min(left + 12, box.width - 120) + 'px';
    tip.style.top = '8px';
    tip.style.opacity = 1;
  }
  function hide() { cross.setAttribute('opacity', 0); dots.forEach(d => d.setAttribute('opacity', 0)); tip.style.opacity = 0; }
  hit.addEventListener('pointermove', show);
  hit.addEventListener('pointerleave', hide);
})();
