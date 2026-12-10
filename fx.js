/* Effekte für alle Seiten: Konfetti, fallende Herzen, Einblenden, Bewegung abschaltbar.
   Bewegung ist aus, wenn das Handy "Bewegung reduzieren" eingestellt hat
   oder der Gast unten auf der Seite "Animationen aus" tippt (wird gemerkt). */
(function () {
  var KEY = 'dd-motion';
  var mq = window.matchMedia ? matchMedia('(prefers-reduced-motion: reduce)') : { matches: false };
  function stored() { try { return localStorage.getItem(KEY); } catch (e) { return null; } }
  function motion() { return !mq.matches && stored() !== 'off'; }
  function apply() { document.documentElement.classList.toggle('no-motion', !motion()); }
  apply();

  /* ---------- Canvas für Konfetti & Herzen ---------- */
  var cv, cx, W, H, DPR = Math.min(2, window.devicePixelRatio || 1), P = [], running = false;
  function ensure() {
    if (cv) return;
    cv = document.createElement('canvas');
    cv.setAttribute('aria-hidden', 'true');
    cv.style.cssText = 'position:fixed;inset:0;width:100%;height:100%;pointer-events:none;z-index:90';
    document.body.appendChild(cv);
    cx = cv.getContext('2d');
    size(); addEventListener('resize', size);
  }
  function size() { W = cv.width = innerWidth * DPR; H = cv.height = innerHeight * DPR; }
  var COL = ['#FFFFFF', '#E1352A', '#F2B441', '#FFD9CF', '#A82A1F'];
  function heart(g, r) { g.beginPath(); g.moveTo(0, r * .3); g.bezierCurveTo(r, -r * .6, r * 1.1, r * .5, 0, r * 1.1); g.bezierCurveTo(-r * 1.1, r * .5, -r, -r * .6, 0, r * .3); g.closePath(); g.fill(); }
  function add(p) { P.push(p); if (!running) { running = true; requestAnimationFrame(draw); } }
  function draw() {
    cx.clearRect(0, 0, W, H);
    P = P.filter(function (p) { return p.l < p.m; });
    for (var i = 0; i < P.length; i++) {
      var p = P[i]; p.l++;
      if (p.fall) { p.x += Math.sin((p.l + p.t) / 28) * .6 * DPR; p.y += p.vy; }
      else { p.vy += p.g; p.x += p.vx; p.y += p.vy; p.vx *= .985; }
      p.rot += p.vr;
      cx.save(); cx.translate(p.x, p.y); cx.rotate(p.rot);
      cx.globalAlpha = p.fall ? Math.min(1, (p.m - p.l) / 40, p.l / 20) * .9 : 1 - Math.pow(p.l / p.m, 3);
      cx.fillStyle = p.c;
      if (p.s === 0) heart(cx, p.r); else if (p.s === 1) cx.fillRect(-p.r / 2, -p.r, p.r, p.r * 2); else { cx.beginPath(); cx.arc(0, 0, p.r / 1.6, 0, 7); cx.fill(); }
      cx.restore();
    }
    if (P.length) requestAnimationFrame(draw); else { cx.clearRect(0, 0, W, H); running = false; }
  }

  /* Konfettiwolke an einer Stelle (x/y in Pixeln des Fensters) */
  function burst(x, y, n, colors) {
    if (!motion()) return; ensure(); colors = colors || COL;
    for (var i = 0; i < (n || 60); i++) {
      var a = Math.random() * 6.283, sp = (Math.random() * 7 + 2.5) * DPR;
      add({ x: x * DPR, y: y * DPR, vx: Math.cos(a) * sp, vy: Math.sin(a) * sp - 4 * DPR, g: .2 * DPR, l: 0, m: 70 + Math.random() * 40,
        r: (Math.random() * 4 + 4) * DPR, rot: Math.random() * 6, vr: (Math.random() - .5) * .35, c: colors[(Math.random() * colors.length) | 0], s: (Math.random() * 3) | 0 });
    }
  }
  /* Zwei Konfettikanonen von unten links und rechts */
  function cannons() {
    if (!motion()) return; ensure();
    [[0, 1], [1, -1]].forEach(function (side, k) {
      setTimeout(function () {
        for (var i = 0; i < 70; i++) {
          var sp = (Math.random() * 9 + 11) * DPR, a = (-Math.PI / 2) + side[1] * (Math.random() * .55 + .2);
          add({ x: side[0] * W, y: H * .95, vx: Math.cos(a) * sp, vy: Math.sin(a) * sp, g: .22 * DPR, l: 0, m: 110 + Math.random() * 50,
            r: (Math.random() * 4 + 4) * DPR, rot: Math.random() * 6, vr: (Math.random() - .5) * .4, c: COL[(Math.random() * COL.length) | 0], s: (Math.random() * 3) | 0 });
        }
      }, k * 180);
    });
  }
  /* Ein paar Herzen, die langsam herunterschweben */
  function hearts(n) {
    if (!motion()) return; ensure();
    for (var i = 0; i < (n || 14); i++) {
      add({ fall: true, x: Math.random() * W, y: -40 * DPR - Math.random() * H * .5, vy: (Math.random() * .8 + .9) * DPR, l: 0, m: 420 + Math.random() * 120, t: Math.random() * 100,
        r: (Math.random() * 5 + 6) * DPR, rot: (Math.random() - .5) * .5, vr: (Math.random() - .5) * .01, c: ['#FFFFFF', '#FFD9CF', '#F2B441'][i % 3], s: 0 });
    }
  }

  /* ---------- Einblenden beim Scrollen ---------- */
  function reveal() {
    var els = document.querySelectorAll('.rv');
    if (!motion() || !('IntersectionObserver' in window)) { els.forEach(function (e) { e.classList.add('in'); }); return; }
    var io = new IntersectionObserver(function (en) {
      en.forEach(function (x) { if (x.isIntersecting) { x.target.classList.add('in'); io.unobserve(x.target); } });
    }, { threshold: .1 });
    els.forEach(function (e) { io.observe(e); });
  }

  /* ---------- Schalter "Animationen aus/an" (Konfetti, Herzen, Zoom, Einblenden) ---------- */
  function toggles() {
    document.querySelectorAll('[data-motion-toggle]').forEach(function (b) {
      if (mq.matches) { b.hidden = true; return; }
      function label() { var on = motion(); b.textContent = on ? 'Animationen aus' : 'Animationen an'; b.setAttribute('aria-pressed', String(!on)); }
      label();
      b.addEventListener('click', function () {
        try { localStorage.setItem(KEY, motion() ? 'off' : 'on'); } catch (e) {}
        apply(); label();
        if (!motion()) { P = []; document.querySelectorAll('.rv').forEach(function (e) { e.classList.add('in'); }); }
      });
    });
  }

  window.DD = { motion: motion, burst: burst, cannons: cannons, hearts: hearts };
  function init() { reveal(); toggles(); }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init); else init();
})();
