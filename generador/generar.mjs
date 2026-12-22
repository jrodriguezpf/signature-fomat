// Generador de firmas FOMAT.
//
// Lee los usuarios de Microsoft 365 (Graph, permisos de aplicación User.Read.All y
// ProfilePhoto.Read.All), genera su firma y la deja en ./salida como archivos estáticos:
//
//   salida/firmas/<sha256(email)>.json   { html, imagenes: [{ nombre, url }] }
//   salida/firmas/<sha256(email)>.png    foto con el aro naranja
//   salida/comun/*.png                   banner e iconos compartidos
//
// Uso:
//   TENANT_ID=... CLIENT_ID=... CLIENT_SECRET=... node generar.mjs
//   node generar.mjs --demo demo/usuarios.json      (sin M365, con datos locales)

import { createHash } from "node:crypto";
import { mkdir, readFile, readdir, writeFile, copyFile } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import sharp from "sharp";
import { renderFirma } from "./plantilla.mjs";

const AQUI = path.dirname(fileURLToPath(import.meta.url));
const ASSETS = path.join(AQUI, "..", "assets");
const SALIDA = path.join(AQUI, "salida");
const PREVIA = path.join(AQUI, "vista-previa"); // fuera de salida/: no se publica
const MARCADOR_URL = "https://firmas.TU-DOMINIO.org";
// En GitHub Actions (repo público) no se escriben nombres ni correos en el log.
const DISCRETO = process.env.GITHUB_ACTIONS === "true" || process.env.DISCRETO === "1";
const log = (...a) => { if (!DISCRETO) console.log(...a); };
const cfg = JSON.parse(await readFile(path.join(AQUI, "config.json"), "utf8"));

export const claveUsuario = (email) =>
  createHash("sha256").update(String(email).trim().toLowerCase()).digest("hex");

// ---------- Foto con aro naranja ----------
const TAM = 300; // se muestra a 150px: el doble para pantallas retina
export async function fotoConAro(buffer) {
  const r = 108; // radio de la foto
  const c = TAM / 2;
  const foto = await sharp(buffer).resize(r * 2, r * 2, { fit: "cover", position: "attention" }).png().toBuffer();
  const mascara = Buffer.from(`<svg width="${r * 2}" height="${r * 2}"><circle cx="${r}" cy="${r}" r="${r}" fill="#fff"/></svg>`);
  const fotoCircular = await sharp(foto).composite([{ input: mascara, blend: "dest-in" }]).png().toBuffer();

  // Arco de ~290° abierto arriba a la izquierda, como en la firma original.
  const R = 132, grosor = 22;
  const p = (ang) => [c + R * Math.cos((ang * Math.PI) / 180), c + R * Math.sin((ang * Math.PI) / 180)];
  const [x1, y1] = p(170), [x2, y2] = p(-100);
  const aro = Buffer.from(
    `<svg width="${TAM}" height="${TAM}" xmlns="http://www.w3.org/2000/svg">` +
      `<path d="M ${x2} ${y2} A ${R} ${R} 0 1 1 ${x1} ${y1}" fill="none" stroke="#FF6600" stroke-width="${grosor}" stroke-linecap="round"/>` +
      `</svg>`
  );
  return sharp({ create: { width: TAM, height: TAM, channels: 4, background: { r: 255, g: 255, b: 255, alpha: 0 } } })
    .composite([
      { input: fotoCircular, left: c - r, top: c - r },
      { input: aro, left: 0, top: 0 },
    ])
    .png({ compressionLevel: 9, palette: true, quality: 90 })
    .toBuffer();
}

// ---------- Microsoft Graph ----------
async function tokenGraph() {
  const { TENANT_ID, CLIENT_ID, CLIENT_SECRET } = process.env;
  if (!TENANT_ID || !CLIENT_ID || !CLIENT_SECRET) throw new Error("Faltan TENANT_ID, CLIENT_ID o CLIENT_SECRET");
  const res = await fetch(`https://login.microsoftonline.com/${TENANT_ID}/oauth2/v2.0/token`, {
    method: "POST",
    body: new URLSearchParams({
      client_id: CLIENT_ID,
      client_secret: CLIENT_SECRET,
      scope: "https://graph.microsoft.com/.default",
      grant_type: "client_credentials",
    }),
  });
  if (!res.ok) throw new Error(`Token: ${res.status} ${await res.text()}`);
  return (await res.json()).access_token;
}

const separarExtension = (tel = "") => {
  const m = String(tel).match(/^(.*?)(?:\s*(?:ext\.?|x|extensi[oó]n)\s*:?\s*(\d+))$/i);
  return m ? [m[1].trim(), m[2]] : [String(tel).trim(), ""];
};

async function usuariosGraph() {
  const token = await tokenGraph();
  const h = { Authorization: `Bearer ${token}` };
  const campos = "id,displayName,jobTitle,department,businessPhones,mobilePhone,mail,accountEnabled,onPremisesExtensionAttributes";
  const lista = [];
  // SOLO_USUARIOS=correo1,correo2 limita la generación a esos usuarios (para pruebas).
  const solo = (process.env.SOLO_USUARIOS || "").split(",").map((x) => x.trim()).filter(Boolean);
  if (solo.length) {
    for (const id of solo) {
      const res = await fetch(`https://graph.microsoft.com/v1.0/users/${encodeURIComponent(id)}?$select=${campos}`, { headers: h });
      if (!res.ok) {
        // El código de error de Graph (p. ej. Authorization_RequestDenied) no contiene datos personales.
        const codigo = await res.json().then((j) => j?.error?.code, () => "");
        throw new Error(`Usuario ${DISCRETO ? "(oculto)" : id}: ${res.status} ${codigo || ""}`);
      }
      lista.push(await res.json());
    }
  } else {
    let url = `https://graph.microsoft.com/v1.0/users?$select=${campos}&$filter=accountEnabled eq true&$top=999`;
    while (url) {
      const res = await fetch(url, { headers: h });
      if (!res.ok) throw new Error(`Usuarios: ${res.status} ${await res.text()}`);
      const j = await res.json();
      lista.push(...j.value);
      url = j["@odata.nextLink"];
    }
  }
  const salida = [];
  for (const g of lista.filter((u) => u.mail)) {
    const [telefono, extTel] = separarExtension(g.businessPhones?.[0]);
    let foto = null;
    const rf = await fetch(`https://graph.microsoft.com/v1.0/users/${g.id}/photo/$value`, { headers: h });
    if (rf.ok) foto = Buffer.from(await rf.arrayBuffer());
    salida.push({
      email: g.mail,
      nombre: g.displayName,
      cargo: g.jobTitle,
      departamento: g.department,
      telefono,
      extension: g.onPremisesExtensionAttributes?.[cfg.campoExtension] || extTel,
      movil: g.mobilePhone,
      foto,
    });
  }
  return salida;
}

async function usuariosDemo(archivo) {
  const base = path.dirname(path.resolve(archivo));
  const lista = JSON.parse(await readFile(archivo, "utf8"));
  return Promise.all(
    lista.map(async (u) => ({ ...u, foto: u.foto ? await readFile(path.resolve(base, u.foto)) : null }))
  );
}

// ---------- Principal ----------
async function main() {
  const i = process.argv.indexOf("--demo");
  const usuarios = i > 0 ? await usuariosDemo(process.argv[i + 1]) : await usuariosGraph();

  await mkdir(path.join(SALIDA, "firmas"), { recursive: true });
  await mkdir(path.join(SALIDA, "comun"), { recursive: true });
  await mkdir(PREVIA, { recursive: true });
  for (const f of cfg.imagenesComunes) await copyFile(path.join(ASSETS, f), path.join(SALIDA, "comun", f));

  for (const u of usuarios) {
    const clave = claveUsuario(u.email);
    const archivoFoto = "foto.png";
    if (u.foto) await writeFile(path.join(SALIDA, "firmas", `${clave}.png`), await fotoConAro(u.foto));
    const datos = { ...u, tieneFoto: !!u.foto, archivoFoto };

    const imagenes = cfg.imagenesComunes.map((n) => ({ nombre: n, url: `../comun/${n}` }));
    if (u.foto) imagenes.push({ nombre: archivoFoto, url: `${clave}.png` });

    const html = renderFirma(datos, (n) => `cid:${n}`, cfg);
    await writeFile(path.join(SALIDA, "firmas", `${clave}.json`), JSON.stringify({ version: 1, html, imagenes }));

    // Vista previa navegable (rutas de archivo en vez de cid:)
    if (DISCRETO) continue;
    const rutas = Object.fromEntries(imagenes.map((im) => [im.nombre, `../salida/firmas/${im.url}`]));
    const preview = renderFirma(datos, (n) => rutas[n], cfg);
    const nombreArchivo = u.email.split("@")[0].replace(/[^a-z0-9._-]/gi, "_");
    await writeFile(
      path.join(PREVIA, `${nombreArchivo}.html`),
      `<!DOCTYPE html><html><head><meta charset="utf-8"><title>Firma ${u.nombre}</title></head>` +
        `<body style="margin:24px;background:#fff;"><p style="font-family:Arial;font-size:14px;">Hola,<br><br>Este es un correo de prueba.<br><br>Saludos,</p>${preview}</body></html>`
    );
    log(`✓ ${u.email} (${html.length} caracteres de HTML${u.foto ? ", con foto" : ", SIN foto"})`);
    log(`    nombre="${u.nombre || ""}" cargo="${u.cargo || ""}" depto="${u.departamento || ""}" tel="${u.telefono || ""}" ext="${u.extension || ""}" movil="${u.movil || ""}"`);
  }
  // Página raíz mínima (si no, GitHub Pages responde 404 en la URL principal).
  await writeFile(
    path.join(SALIDA, "index.html"),
    `<!DOCTYPE html><html><head><meta charset="utf-8"><title>Firma FOMAT</title></head>` +
      `<body style="font-family:Arial;margin:40px;">Servicio de firmas de FOMAT. El complemento está en <a href="addin/manifest.xml">addin/manifest.xml</a>.</body></html>`
  );

  // Firma básica para quien no tenga archivo propio (p. ej. un empleado nuevo antes de la próxima ejecución).
  const basica = renderFirma({ nombre: "{{NOMBRE}}", tieneFoto: false }, (n) => `cid:${n}`, cfg);
  await writeFile(
    path.join(SALIDA, "comun", "basica.json"),
    JSON.stringify({ version: 1, html: basica, imagenes: cfg.imagenesComunes.map((n) => ({ nombre: n, url: `../comun/${n}` })) })
  );

  // Copia el add-in con la URL pública ya puesta (URL_BASE=https://firmas.midominio.org).
  const URL_BASE = (process.env.URL_BASE || "").replace(/\/$/, "");
  if (URL_BASE) {
    const ORIGEN = path.join(AQUI, "..", "addin");
    await mkdir(path.join(SALIDA, "addin"), { recursive: true });
    for (const ent of await readdir(ORIGEN, { withFileTypes: true })) {
      if (!ent.isFile()) continue;
      const f = ent.name;
      // Configuración del hosting (Azure: staticwebapp.config.json; Cloudflare/Netlify: _headers) va en la raíz.
      const destino = ["staticwebapp.config.json", "_headers"].includes(f) ? path.join(SALIDA, f) : path.join(SALIDA, "addin", f);
      if (/\.(xml|js|html|json)$/.test(f)) {
        const txt = (await readFile(path.join(ORIGEN, f), "utf8"))
          .replaceAll(MARCADOR_URL, URL_BASE)
          .replace(/<AppDomain>[^<]*<\/AppDomain>/, `<AppDomain>${new URL(URL_BASE).origin}</AppDomain>`)
          .replaceAll("firmas.TU-DOMINIO.org", new URL(URL_BASE).host); // validDomains del manifest.json
        await writeFile(destino, txt);
      } else await copyFile(path.join(ORIGEN, f), destino);
    }
    console.log(`Add-in copiado a salida/addin con URL ${URL_BASE}`);
  } else {
    console.log("(Define URL_BASE para copiar también el add-in a ./salida)");
  }
  console.log(`\n${usuarios.length} firmas generadas en salida/`);
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  main().catch((e) => {
    console.error(e);
    process.exit(1);
  });
}
