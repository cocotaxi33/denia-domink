/* Gemeinsame Navigation unten für alle Seiten (Startseite, /rsvp, /abend, /datenschutz).
   Eine Datei, damit die Leiste überall gleich aussieht. */
(function () {
  var WEDDING = new Date(2027, 4, 29, 0, 0, 0).getTime();
  var afterWedding = Date.now() >= WEDDING;
  var path = location.pathname.replace(/\.html$/, '').replace(/\/$/, '') || '/';

  var icons = {
    check: '<path d="M20 6 9 17l-5-5"/>',
    clock: '<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/>',
    help: '<circle cx="12" cy="12" r="9"/><path d="M9.5 9.5a2.5 2.5 0 1 1 3.5 2.3c-.6.3-1 .8-1 1.5v.5"/><path d="M12 17h.01"/>',
    camera: '<path d="M4 8h3l2-3h6l2 3h3v11H4z"/><circle cx="12" cy="13" r="3.5"/>'
  };
  var items = [
    afterWedding
      ? { label: 'Fotos', href: 'https://fotos.denia-und-dominik.de', icon: 'camera', key: 'fotos' }
      : { label: 'Zusagen', href: '/rsvp', icon: 'check', key: '/rsvp' },
    { label: 'Ablauf', href: '/#ablauf', icon: 'clock', key: 'ablauf' },
    { label: 'Fragen', href: '/#fragen', icon: 'help', key: 'fragen' }
  ];

  var css = '' +
    '.dd-nav{position:fixed;left:0;right:0;bottom:0;z-index:70;background:#fff;border-top:1px solid #EFD9C6;' +
    'box-shadow:0 -6px 20px rgba(44,42,40,.08);padding-bottom:env(safe-area-inset-bottom);transition:transform .2s}' +
    '.dd-nav ul{display:flex;max-width:560px;margin:0 auto;padding:0;list-style:none}' +
    '.dd-nav li{flex:1}' +
    '.dd-nav a{display:flex;flex-direction:column;align-items:center;justify-content:center;gap:3px;min-height:60px;' +
    'font:600 13px "Fredoka",system-ui,sans-serif;color:#5A4F48;text-decoration:none;border-top:3px solid transparent}' +
    '.dd-nav svg{width:24px;height:24px;fill:none;stroke:currentColor;stroke-width:2;stroke-linecap:round;stroke-linejoin:round}' +
    '.dd-nav a[aria-current],.dd-nav a:hover{color:#C32A20}' +
    '.dd-nav a[aria-current]{border-top-color:#C32A20}' +
    '.dd-nav a:focus-visible{outline:3px solid #C32A20;outline-offset:-3px}' +
    'body.dd-typing .dd-nav{transform:translateY(110%)}' +
    'body{padding-bottom:calc(64px + env(safe-area-inset-bottom))}' +
    'html{scroll-padding-bottom:80px}' +
    '@media print{.dd-nav{display:none}}';

  var style = document.createElement('style');
  style.textContent = css;
  document.head.appendChild(style);

  var nav = document.createElement('nav');
  nav.className = 'dd-nav';
  nav.setAttribute('aria-label', 'Navigation');
  var ul = document.createElement('ul');
  items.forEach(function (it) {
    var li = document.createElement('li');
    var a = document.createElement('a');
    a.href = it.href;
    if (it.key === path) a.setAttribute('aria-current', 'page');
    a.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true">' + icons[it.icon] + '</svg><span></span>';
    a.lastChild.textContent = it.label;
    li.appendChild(a);
    ul.appendChild(li);
  });
  nav.appendChild(ul);
  document.body.appendChild(nav);

  // Auf der Startseite: Ablauf/Fragen markieren, je nachdem, was gerade sichtbar ist
  if (path === '/' && 'IntersectionObserver' in window) {
    var links = { ablauf: ul.children[1].firstChild, fragen: ul.children[2].firstChild };
    var io = new IntersectionObserver(function (entries) {
      entries.forEach(function (e) {
        var l = links[e.target.id];
        if (!l) return;
        if (e.isIntersecting) { Object.keys(links).forEach(function (k) { links[k].removeAttribute('aria-current'); }); l.setAttribute('aria-current', 'location'); }
      });
    }, { rootMargin: '-40% 0px -50% 0px' });
    ['ablauf', 'fragen'].forEach(function (id) { var el = document.getElementById(id); if (el) io.observe(el); });
    var top = new IntersectionObserver(function (entries) {
      if (entries[0].isIntersecting) Object.keys(links).forEach(function (k) { links[k].removeAttribute('aria-current'); });
    });
    var hero = document.querySelector('.hero'); if (hero) top.observe(hero);
  }

  // Beim Tippen in Formularfeldern ausblenden, damit die Leiste nichts verdeckt
  document.addEventListener('focusin', function (e) {
    if (e.target.matches && e.target.matches('input:not([type=checkbox]):not([type=radio]), textarea, select')) document.body.classList.add('dd-typing');
  });
  document.addEventListener('focusout', function () {
    setTimeout(function () {
      var a = document.activeElement;
      if (!a || !a.matches || !a.matches('input:not([type=checkbox]):not([type=radio]), textarea, select')) document.body.classList.remove('dd-typing');
    }, 50);
  });
})();
