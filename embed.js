// Halaman ini ditampilkan di dalam kerangka index.html.
// Kalau dibuka langsung (mis. dari bookmark), alihkan ke kerangka supaya navigasi tetap ada.
(function(){
  if(window.self === window.top){
    var parts = location.pathname.split("/").filter(function(p){ return p && p !== "index.html"; });
    var page = parts.pop();
    location.replace("../index.html#" + page);
    return;
  }
  var style = document.createElement("style");
  style.textContent = '.sidebar,.sidebar-backdrop,.hamburger-btn,.topbar a[href="../index.html"]{display:none !important}';
  document.head.appendChild(style);
})();
