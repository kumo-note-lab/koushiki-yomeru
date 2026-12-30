/* 終了日までの残りの日数を、開いた日から数えて入れる。行き先の行が畳んだ中にある時は、開いて見せる。 */
(function () {
  var kyou = new Date();
  kyou.setHours(0, 0, 0, 0);
  var L = document.querySelectorAll('[data-hi]');
  for (var i = 0; i < L.length; i++) {
    var p = L[i].getAttribute('data-hi').split('-');
    var n = Math.round((new Date(+p[0], p[1] - 1, +p[2]) - kyou) / 864e5);
    if (n < 0) { continue; }
    // 1年を超える時は、年と月で出す
    var t = n + '日';
    if (n > 365) {
      var m = (+p[0] - kyou.getFullYear()) * 12 + (p[1] - 1 - kyou.getMonth()) - (+p[2] < kyou.getDate() ? 1 : 0);
      t = Math.floor(m / 12) + '年' + (m % 12 ? (m % 12) + 'か月' : '');
    }
    L[i].textContent = n === 0 ? '今日' : 'あと' + t;
    L[i].className = 'ato' + (n <= 30 ? ' sugu' : n <= 90 ? ' chikai' : '');
  }
  var a = location.hash.slice(1) && document.getElementById(location.hash.slice(1));
  var h = a && a.closest('details');
  if (h) { h.open = true; a.scrollIntoView(); }
})();
