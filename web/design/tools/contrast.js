// Run in the page: the five texts with the lowest contrast. A 1 can be false when the plain colour is behind a picture or a moving piece: look at it.
(() => {
  const nums = (c) => (c.match(/[\d.]+/g) || [0, 0, 0, 0]).map(Number);
  const light = ([r, g, b]) => { const f = (v) => ((v /= 255) <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4); return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b); };
  const ratio = (a, b) => +((Math.max(a, b) + 0.05) / (Math.min(a, b) + 0.05)).toFixed(1);
  const found = [], walk = document.createTreeWalker(document.querySelector('.stage'), 4);
  while (walk.nextNode()) {
    const t = walk.currentNode, e = t.parentElement, box = e.getBoundingClientRect();
    if (!t.data.trim() || e.closest('style,script,svg,option') || !box.width || !box.height) continue;
    let b = e, back;
    while (b && !back) { const c = nums(getComputedStyle(b).backgroundColor); if (c.length < 4 || c[3] > 0.9) back = c; b = b.parentElement; }
    found.push([ratio(light(nums(getComputedStyle(e).color)), light(back || [0, 0, 0])), t.data.trim().slice(0, 22)]);
  }
  for (const i of document.querySelectorAll('input.field,select.field')) { const c = getComputedStyle(i); found.push([ratio(light(nums(c.color)), light(nums(c.backgroundColor))), 'field']); }
  found.sort((a, b) => a[0] - b[0]);
  const wide = [...document.querySelectorAll('.scroll')].some((s) => s.scrollWidth > s.clientWidth + 1);
  return `${found.length} texts; lowest ${JSON.stringify(found.slice(0, 5))}${wide ? ' TOO WIDE' : ''}`;
})()
