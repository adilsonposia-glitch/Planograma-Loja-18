/* Padrão GAN / supermarket-visual: movimento só se o sistema não pediu menos animação.
   Sem JS (ou com prefers-reduced-motion) a página já mostra o valor final. */
(function () {
  if (!window.matchMedia || !matchMedia("(prefers-reduced-motion: reduce)").matches) {
    document.documentElement.classList.add("anima");
  }
  var anima = document.documentElement.classList.contains("anima");
  var blocos = document.querySelectorAll("[data-anima]");
  function formatar(v, casas) {
    return v.toLocaleString("pt-BR", { minimumFractionDigits: casas, maximumFractionDigits: casas });
  }
  function contar(el, atraso) {
    var alvo = parseFloat(el.dataset.contar);
    var casas = parseInt(el.dataset.casas || "0", 10);
    var pre = el.dataset.prefixo || "";
    var suf = el.dataset.sufixo || "";
    var final = el.textContent;
    if (isNaN(alvo)) return;
    var dur = 1100;
    var t0 = null;
    el.textContent = pre + formatar(0, casas) + suf;
    function passo(t) {
      if (t0 === null) t0 = t;
      var p = Math.min((t - t0) / dur, 1);
      var e = 1 - Math.pow(1 - p, 3);
      el.textContent = p < 1 ? pre + formatar(alvo * e, casas) + suf : final;
      if (p < 1) requestAnimationFrame(passo);
    }
    setTimeout(function () {
      requestAnimationFrame(passo);
    }, atraso);
  }
  function ativar(bloco) {
    if (bloco.classList.contains("ativo")) return;
    bloco.classList.add("ativo");
    if (anima) {
      bloco.querySelectorAll("[data-contar]").forEach(function (el, i) {
        contar(el, i * 90);
      });
    }
  }
  if (!anima) return;
  if (!("IntersectionObserver" in window)) {
    blocos.forEach(ativar);
    return;
  }
  var obs = new IntersectionObserver(
    function (itens) {
      itens.forEach(function (i) {
        if (i.isIntersecting) {
          ativar(i.target);
          obs.unobserve(i.target);
        }
      });
    },
    { threshold: 0.25 }
  );
  blocos.forEach(function (b) {
    obs.observe(b);
  });
})();
