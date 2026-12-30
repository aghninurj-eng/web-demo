// Login bersama: password diperiksa Apps Script (Script Property ACCESS_KEY), tidak ditulis di halaman.
(function(){
  var STORE = "kyx_key";
  var waiting = null; // satu layar password untuk semua permintaan yang sedang menunggu

  function savedKey(){ return sessionStorage.getItem(STORE) || sessionStorage.getItem("dash_key") || ""; }
  function forget(key){
    [STORE, "dash_key"].forEach(function(n){ if(sessionStorage.getItem(n) === key) sessionStorage.removeItem(n); });
  }

  function askKey(message){
    if(waiting) return waiting;
    waiting = new Promise(function(resolve){
      var box = document.createElement("div");
      box.id = "kyxAuth";
      box.style.cssText = "position:fixed;inset:0;z-index:99999;background:#151829;display:flex;align-items:center;justify-content:center;padding:20px;font-family:Inter,sans-serif";
      box.innerHTML = '<form style="background:#fff;border-radius:14px;padding:28px;width:100%;max-width:320px;text-align:center">'
        + '<h2 style="font-size:17px;margin:0 0 6px;color:#151829">Masukkan password</h2>'
        + '<p id="kyxAuthMsg" style="font-size:12px;color:#E5486A;margin:0 0 12px;min-height:16px"></p>'
        + '<input type="password" id="kyxAuthInput" autocomplete="current-password" style="width:100%;box-sizing:border-box;padding:10px;border:1px solid #E4E7EF;border-radius:8px;margin-bottom:10px;font-size:14px"/>'
        + '<button type="submit" style="width:100%;padding:10px;border:0;border-radius:8px;background:#4F6EF7;color:#fff;font-weight:600;cursor:pointer">Masuk</button></form>';
      document.body.appendChild(box);
      box.querySelector("#kyxAuthMsg").textContent = message || "";
      var input = box.querySelector("#kyxAuthInput");
      input.focus();
      box.querySelector("form").addEventListener("submit", function(e){
        e.preventDefault();
        if(!input.value) return;
        sessionStorage.setItem(STORE, input.value);
        box.remove(); waiting = null;
        resolve(input.value);
      });
    });
    return waiting;
  }

  function send(url, action, payload, key){
    return fetch(url, { method:"POST", body: JSON.stringify({ action: action, payload: payload, key: key, token: key }) })
      .then(function(res){ return res.json(); })
      .then(function(result){
        // Masa peralihan: Apps Script versi lama hanya bisa membaca lewat GET
        if(action.indexOf("get") === 0 && result && result.success === false && /unknown action/i.test(result.error)){
          return fetch(url + "?action=" + action + "&token=" + encodeURIComponent(key))
            .then(function(res){ return res.json(); });
        }
        return result;
      });
  }

  // Menghasilkan respons server; meminta password bila belum ada atau ditolak
  function request(url, action, payload, message){
    var key = savedKey();
    return (key ? Promise.resolve(key) : askKey(message)).then(function(k){
      return send(url, action, payload, k).then(function(result){
        if(result && result.success === false){
          if(/^unauthorized$/i.test(result.error)){
            forget(k);
            return request(url, action, payload, "Password salah, coba lagi.");
          }
          throw result.error || "Gagal";
        }
        return result;
      });
    });
  }

  window.kyxRequest = request;
})();
