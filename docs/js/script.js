(function(){
  var lento = matchMedia('(prefers-reduced-motion: reduce)').matches;

  /* la barra cambia de piel sobre la banda oscura */
  var bar = document.getElementById('bar'), noche = document.getElementById('trabajo');
  function pintaBarra(){
    bar.classList.toggle('sticky', scrollY > 8);
    var r = noche.getBoundingClientRect(), h = bar.offsetHeight;
    bar.classList.toggle('night', r.top <= h*0.6 && r.bottom >= h);
  }
  addEventListener('scroll', pintaBarra, {passive:true});
  pintaBarra();

  /* cifras */
  function cuenta(el){
    var fin = +el.dataset.n, suf = el.dataset.suf || '', sep = el.dataset.sep;
    if (lento){ el.textContent = (sep ? fin.toLocaleString('es-CL') : fin) + suf; return; }
    var t0 = null, dur = 1150;
    requestAnimationFrame(function paso(t){
      if (!t0) t0 = t;
      var q = Math.min((t-t0)/dur, 1), e = 1 - Math.pow(1-q, 3), v = Math.round(fin*e);
      el.textContent = (sep ? v.toLocaleString('es-CL') : v) + suf;
      if (q < 1) requestAnimationFrame(paso);
    });
  }
  var io = new IntersectionObserver(function(es){
    es.forEach(function(e){ if (e.isIntersecting){ cuenta(e.target); io.unobserve(e.target); } });
  }, {threshold:.6});
  document.querySelectorAll('.c b').forEach(function(b){ io.observe(b); });

  /* filas de proyectos */
  document.querySelectorAll('.fila button').forEach(function(b){
    b.addEventListener('click', function(){
      var f = b.closest('.fila'), ab = f.hasAttribute('open');
      if (ab){ f.removeAttribute('open'); b.setAttribute('aria-expanded','false'); }
      else { f.setAttribute('open',''); b.setAttribute('aria-expanded','true'); }
    });
  });

  /* la cinta se duplica para correr sin salto */
  var pista = document.getElementById('pista');
  if (!lento && pista) pista.innerHTML += pista.innerHTML;

  /* menú activo */
  var links = [].slice.call(document.querySelectorAll('.menu a'));
  var secs = links.map(function(a){ return document.querySelector(a.getAttribute('href')); });
  var activo = -1;
  function marca(){
    var linea = innerHeight * 0.35, k = -1;
    for (var j = 0; j < secs.length; j++){
      if (secs[j] && secs[j].getBoundingClientRect().top <= linea) k = j;
    }
    if (k === activo) return;
    activo = k;
    links.forEach(function(a,j){ a.setAttribute('aria-current', j === k ? 'true' : 'false'); });
  }
  addEventListener('scroll', marca, {passive:true});
  marca();
})();
