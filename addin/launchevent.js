/*
 * Add-in de firmas FOMAT: inserta la firma corporativa al redactar un correo.
 *
 * Se ejecuta en dos entornos:
 *  - Outlook clásico de Windows: runtime solo-JavaScript (sin DOM). Por eso el código evita
 *    async/await, módulos, btoa, URL y crypto.subtle, y usa solo Promise + fetch.
 *  - Outlook web, Outlook nuevo y Mac: se carga desde commands.html.
 */

var URL_BASE = "https://firmas.TU-DOMINIO.org";

// ---------- SHA-256 (igual que claveUsuario() del generador) ----------
function sha256Hex(texto) {
  function rotr(n, x) { return (x >>> n) | (x << (32 - n)); }
  var K = [
    0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
    0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
    0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
    0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
    0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
    0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
    0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
    0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2
  ];
  // UTF-8
  var bytes = [];
  var s = unescape(encodeURIComponent(texto));
  for (var i = 0; i < s.length; i++) bytes.push(s.charCodeAt(i));
  var bitLen = bytes.length * 8;
  bytes.push(0x80);
  while (bytes.length % 64 !== 56) bytes.push(0);
  for (var j = 7; j >= 0; j--) bytes.push(j >= 4 ? 0 : (bitLen >>> (j * 8)) & 0xff);

  var H = [0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19];
  var W = new Array(64);
  for (var off = 0; off < bytes.length; off += 64) {
    for (var t = 0; t < 16; t++)
      W[t] = (bytes[off + 4 * t] << 24) | (bytes[off + 4 * t + 1] << 16) | (bytes[off + 4 * t + 2] << 8) | bytes[off + 4 * t + 3];
    for (t = 16; t < 64; t++) {
      var s0 = rotr(7, W[t - 15]) ^ rotr(18, W[t - 15]) ^ (W[t - 15] >>> 3);
      var s1 = rotr(17, W[t - 2]) ^ rotr(19, W[t - 2]) ^ (W[t - 2] >>> 10);
      W[t] = (W[t - 16] + s0 + W[t - 7] + s1) | 0;
    }
    var a = H[0], b = H[1], c = H[2], d = H[3], e = H[4], f = H[5], g = H[6], h = H[7];
    for (t = 0; t < 64; t++) {
      var S1 = rotr(6, e) ^ rotr(11, e) ^ rotr(25, e);
      var ch = (e & f) ^ (~e & g);
      var t1 = (h + S1 + ch + K[t] + W[t]) | 0;
      var S0 = rotr(2, a) ^ rotr(13, a) ^ rotr(22, a);
      var maj = (a & b) ^ (a & c) ^ (b & c);
      var t2 = (S0 + maj) | 0;
      h = g; g = f; f = e; e = (d + t1) | 0; d = c; c = b; b = a; a = (t1 + t2) | 0;
    }
    H[0] = (H[0] + a) | 0; H[1] = (H[1] + b) | 0; H[2] = (H[2] + c) | 0; H[3] = (H[3] + d) | 0;
    H[4] = (H[4] + e) | 0; H[5] = (H[5] + f) | 0; H[6] = (H[6] + g) | 0; H[7] = (H[7] + h) | 0;
  }
  var hex = "";
  for (i = 0; i < 8; i++) hex += ("00000000" + (H[i] >>> 0).toString(16)).slice(-8);
  return hex;
}

// ---------- Base64 sin btoa ----------
function base64(buffer) {
  var tabla = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
  var b = new Uint8Array(buffer), out = [], i;
  for (i = 0; i + 2 < b.length; i += 3) {
    var n = (b[i] << 16) | (b[i + 1] << 8) | b[i + 2];
    out.push(tabla[(n >> 18) & 63] + tabla[(n >> 12) & 63] + tabla[(n >> 6) & 63] + tabla[n & 63]);
  }
  var resto = b.length - i;
  if (resto === 1) {
    n = b[i] << 16;
    out.push(tabla[(n >> 18) & 63] + tabla[(n >> 12) & 63] + "==");
  } else if (resto === 2) {
    n = (b[i] << 16) | (b[i + 1] << 8);
    out.push(tabla[(n >> 18) & 63] + tabla[(n >> 12) & 63] + tabla[(n >> 6) & 63] + "=");
  }
  return out.join("");
}

function escHtml(s) {
  return String(s || "").replace(/[&<>"']/g, function (c) {
    return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
  });
}

// Une "https://x/firmas/" con "../comun/banner.png" sin usar URL().
function resolver(base, relativa) {
  if (/^https?:\/\//.test(relativa)) return relativa;
  var partes = base.replace(/\/[^\/]*$/, "").split("/");
  var rel = relativa.split("/");
  for (var i = 0; i < rel.length; i++) {
    if (rel[i] === "..") partes.pop();
    else if (rel[i] !== ".") partes.push(rel[i]);
  }
  return partes.join("/");
}

// ---------- Office.js envuelto en promesas ----------
function promesa(fn) {
  return new Promise(function (ok, mal) {
    fn(function (r) {
      if (r.status === Office.AsyncResultStatus.Succeeded) ok(r.value);
      else mal(r.error);
    });
  });
}

function descargarJson(url) {
  return fetch(url, { cache: "no-cache" }).then(function (r) {
    if (!r.ok) throw new Error("HTTP " + r.status + " " + url);
    return r.json();
  });
}

function obtenerFirma() {
  var email = String(Office.context.mailbox.userProfile.emailAddress || "").trim().toLowerCase();
  var urlPropia = URL_BASE + "/firmas/" + sha256Hex(email) + ".json";
  return descargarJson(urlPropia)
    .then(function (f) { f.base = urlPropia; return f; })
    .catch(function () {
      // Sin firma generada todavía: usa la básica con el nombre visible del usuario.
      var urlBasica = URL_BASE + "/comun/basica.json";
      return descargarJson(urlBasica).then(function (f) {
        f.html = f.html.split("{{NOMBRE}}").join(escHtml(Office.context.mailbox.userProfile.displayName));
        f.base = urlBasica;
        return f;
      });
    });
}

function adjuntarImagenes(firma) {
  var item = Office.context.mailbox.item;
  // En secuencia: Outlook no admite bien varias operaciones de adjuntos en paralelo.
  return firma.imagenes.reduce(function (cadena, im) {
    return cadena.then(function () {
      return fetch(resolver(firma.base, im.url), { cache: "no-cache" })
        .then(function (r) {
          if (!r.ok) throw new Error("Imagen " + im.nombre + ": HTTP " + r.status);
          return r.arrayBuffer();
        })
        .then(function (buf) {
          return promesa(function (cb) {
            item.addFileAttachmentFromBase64Async(base64(buf), im.nombre, { isInline: true }, cb);
          });
        });
    });
  }, Promise.resolve());
}

function insertarFirma(event) {
  var item = Office.context.mailbox.item;
  obtenerFirma()
    .then(function (firma) {
      return adjuntarImagenes(firma).then(function () {
        return promesa(function (cb) {
          item.body.setSignatureAsync(firma.html, { coercionType: Office.CoercionType.Html }, cb);
        });
      });
    })
    .then(function () {
      // Evita que Outlook añada además la firma personal del usuario.
      if (item.disableClientSignatureAsync) {
        return promesa(function (cb) { item.disableClientSignatureAsync(cb); }).catch(function () {});
      }
    })
    .catch(function (e) {
      console.error("Firma FOMAT: " + (e && e.message ? e.message : e));
    })
    .then(function () {
      if (event && event.completed) event.completed();
    });
}

// Manejador del evento OnNewMessageCompose y del botón "Insertar firma".
function onNewMessageComposeHandler(event) { insertarFirma(event); }
function insertarFirmaBoton(event) { insertarFirma(event); }

// Outlook web y Outlook nuevo cargan commands.html: inicializa Office.js allí.
// (En Outlook clásico, runtime solo-JS, onReady puede no existir: por eso se comprueba.)
if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
  Office.onReady(function () {});
}

if (typeof Office !== "undefined" && Office.actions) {
  Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
  Office.actions.associate("insertarFirmaBoton", insertarFirmaBoton);
}

// Para las pruebas en Node.
if (typeof module !== "undefined") module.exports = { sha256Hex: sha256Hex, base64: base64, resolver: resolver };
