// Plantilla HTML de la firma FOMAT.
// Pensada para Outlook (motor de Word): tablas, estilos en línea, sin border-radius ni flex.
// Las imágenes se referencian con `src(nombre)`: en el add-in es "cid:nombre" (adjunto en línea);
// en la vista previa es una ruta de archivo.

const NARANJA = "#FF6600";
const TEXTO = "#222222";

const esc = (s = "") =>
  String(s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));

const telHref = (t) => "tel:" + String(t).replace(/[^\d+]/g, "");

/**
 * @param {object} u   datos del usuario: nombre, cargo, departamento, telefono, extension, movil, web
 * @param {(nombre:string)=>string} src  resuelve el src de cada imagen
 * @param {object} cfg configuración (urls de enlace, aviso legal)
 */
export function renderFirma(u, src, cfg) {
  const fila = (html) => `<tr><td style="padding:0;">${html}</td></tr>`;
  const lineas = [];

  lineas.push(
    `<tr><td style="padding:0 0 2px 0;font-family:Arial,Helvetica,sans-serif;font-size:20px;line-height:24px;font-weight:bold;color:${TEXTO};">${esc(u.nombre)}</td></tr>`
  );
  if (u.cargo)
    lineas.push(
      `<tr><td style="padding:0 0 4px 0;font-family:Arial,Helvetica,sans-serif;font-size:16px;line-height:20px;font-weight:bold;color:${NARANJA};">${esc(u.cargo)}</td></tr>`
    );
  if (u.departamento)
    lineas.push(
      `<tr><td style="padding:0 0 12px 0;font-family:Arial,Helvetica,sans-serif;font-size:11px;line-height:14px;font-weight:bold;letter-spacing:0.5px;color:${TEXTO};">${esc(String(u.departamento).toUpperCase())}</td></tr>`
    );

  const icono = (nombre, alt) =>
    `<img src="${src(nombre)}" width="16" height="16" alt="${alt}" style="display:block;border:0;width:16px;height:16px;">`;
  const contacto = (nombreIcono, alt, contenido) =>
    `<tr><td style="padding:3px 0;"><table border="0" cellpadding="0" cellspacing="0" style="border-collapse:collapse;"><tr>` +
    `<td style="padding:0 8px 0 0;vertical-align:middle;">${icono(nombreIcono, alt)}</td>` +
    `<td style="vertical-align:middle;font-family:Arial,Helvetica,sans-serif;font-size:13px;line-height:16px;color:${TEXTO};">${contenido}</td>` +
    `</tr></table></td></tr>`;

  if (u.telefono) {
    let t = `<a href="${telHref(u.telefono)}" style="color:${TEXTO};text-decoration:none;">${esc(u.telefono)}</a>`;
    if (u.extension) t += `&nbsp;&nbsp;&nbsp;<b>Ext:</b>&nbsp;${esc(u.extension)}`;
    lineas.push(contacto("icono-telefono.png", "Tel", t));
  }
  if (u.movil)
    lineas.push(
      contacto("icono-telefono.png", "Cell", `<a href="${telHref(u.movil)}" style="color:${TEXTO};text-decoration:none;">${esc(u.movil)}</a>&nbsp;<span style="color:#777777;">(Cell)</span>`)
    );
  lineas.push(
    contacto(
      "icono-web.png",
      "Web",
      `<a href="${esc(cfg.web.url)}" style="color:${TEXTO};text-decoration:none;font-weight:bold;">${esc(cfg.web.texto)}</a>`
    )
  );

  const foto = u.tieneFoto
    ? `<img src="${src(u.archivoFoto)}" width="150" height="150" alt="${esc(u.nombre)}" style="display:block;border:0;width:150px;height:150px;">`
    : "";

  return (
    `<table id="fomat-firma" border="0" cellpadding="0" cellspacing="0" style="border-collapse:collapse;width:600px;font-family:Arial,Helvetica,sans-serif;">` +
    // Bloque principal: foto | barra naranja | datos
    fila(
      `<table border="0" cellpadding="0" cellspacing="0" style="border-collapse:collapse;"><tr>` +
        (foto ? `<td style="padding:0 20px 0 0;vertical-align:middle;">${foto}</td>` : "") +
        `<td width="4" style="width:4px;background:${NARANJA};font-size:0;line-height:0;">&nbsp;</td>` +
        `<td style="padding:4px 0 4px 18px;vertical-align:middle;"><table border="0" cellpadding="0" cellspacing="0" style="border-collapse:collapse;">${lineas.join("")}</table></td>` +
        `</tr></table>`
    ) +
    // Banner con logo y premios
    fila(
      `<a href="${esc(cfg.banner.url)}" style="display:block;border:0;padding-top:14px;"><img src="${src("banner.png")}" width="600" height="75" alt="${esc(cfg.banner.alt)}" style="display:block;border:0;width:600px;height:75px;"></a>`
    ) +
    // Aviso legal
    fila(
      `<p style="margin:10px 0 0 0;font-family:Arial,Helvetica,sans-serif;font-size:9px;line-height:12px;color:#555555;text-align:justify;">${cfg.avisoLegal}</p>`
    ) +
    `</table>`
  );
}
