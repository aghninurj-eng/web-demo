// Halaman ini ditampilkan di dalam kerangka index.html.
// Kalau dibuka langsung (mis. dari bookmark), alihkan ke kerangka supaya navigasi tetap ada.
(function(){
  if(window.self === window.top){
    var page = location.pathname.split("/").pop().replace(/\.html$/, "");
    location.replace("index.html#" + page);
    return;
  }
  var style = document.createElement("style");
  style.textContent = '.sidebar,.sidebar-backdrop,.hamburger-btn,.topbar a[href="index.html"]{display:none !important}';
  document.head.appendChild(style);
})();
