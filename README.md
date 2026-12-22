# Firma FOMAT: add-in de Outlook

Prototipo de una alternativa propia a CodeTwo. Cuando alguien crea, responde o reenvía un correo en Outlook,
el add-in inserta su firma corporativa con sus datos de Microsoft 365 (nombre, cargo, departamento, teléfono,
extensión y foto de perfil).

![Ejemplo de firma (usuario ficticio)](docs/ejemplo-firma.png)

## Cómo funciona

```
Microsoft 365 (Entra ID + fotos)
        │  cada noche (GitHub Actions)
        ▼
generador/generar.mjs ──► salida/  (archivos estáticos)
                            ├─ firmas/<sha256 del email>.json   HTML de la firma
                            ├─ firmas/<sha256 del email>.png    foto con el aro naranja
                            ├─ comun/  banner, iconos, firma básica
                            └─ addin/  manifest.xml, launchevent.js, commands.html
        │  GitHub Pages (gratis; también sirve Azure Static Web Apps o Cloudflare Pages)
        ▼
Outlook ── evento OnNewMessageCompose ──► launchevent.js
           descarga su JSON, adjunta las imágenes en línea (cid:) y llama a setSignatureAsync
```

- **No hay servidor ni base de datos**: solo archivos estáticos. Si el hosting cae, el correo sigue funcionando
  (simplemente sale sin firma).
- **Sin inicio de sesión en el add-in**: cada usuario descarga el archivo cuyo nombre es el SHA-256 de su email.
  Los datos publicados son los mismos que ya van en cada firma externa (nombre, cargo, teléfono de oficina,
  foto), así que no se expone nada nuevo. No se publica ningún listado de usuarios.
- **Imágenes en línea** (no enlazadas): el destinatario las ve sin pulsar "descargar imágenes". Cada correo pesa
  unos 120 KB de firma, frente a ~620 KB de la firma actual (una sola imagen PNG grande en base64).
- **Texto real** para nombre, cargo y teléfonos: se puede copiar, se lee con las imágenes bloqueadas y puntúa
  mejor en filtros antispam que una firma que es solo una imagen.
- Quien no tenga archivo todavía (p. ej. un empleado nuevo) recibe la **firma básica** con su nombre.

### De dónde sale cada dato

| Firma | Microsoft 365 (Entra ID) |
|---|---|
| Nombre | `displayName` |
| Cargo | `jobTitle` |
| Departamento | `department` (se pone en mayúsculas) |
| Teléfono | primer `businessPhones` |
| Ext | `extensionAttribute1` (configurable en `config.json`), o el final del teléfono si es tipo `... ext 123` |
| Móvil | `mobilePhone` (solo si está relleno) |
| Foto | foto de perfil de M365, recortada en círculo con el aro naranja |

Los campos vacíos no se muestran. El banner, el enlace web y el aviso legal se cambian en `generador/config.json`
y `assets/`.

## Probarlo en local (sin M365)

```bash
cd generador
npm install
npm run demo            # genera salida/ con los usuarios de demo/usuarios.json
# abre vista-previa/*.html en el navegador (usuarios ficticios)
```

## Puesta en marcha

Sigue [GUIA-PRUEBA-REAL.md](GUIA-PRUEBA-REAL.md). Para pasar de la prueba a toda la organización basta con
borrar el secret `SOLO_USUARIOS` y asignar el add-in a todos en el admin center.

## Notas y límites conocidos

- `setSignatureAsync` admite como máximo 30.000 caracteres; la firma ocupa ~3.500.
- El add-in desactiva la firma personal de Outlook en ese correo (`disableClientSignatureAsync`) para que no salgan
  dos firmas. Conviene pedir a los usuarios que borren su firma antigua.
- En Outlook clásico de Windows el código se ejecuta en un runtime solo-JavaScript, por eso `launchevent.js` está
  escrito sin `async/await`, `btoa` ni `crypto.subtle`. Las funciones propias de SHA-256 y Base64 están probadas
  contra las de Node.
- Outlook móvil no ejecuta este add-in (solo escritorio y web). Para eso está la regla del paso 7.
- Tras cambiar foto o cargo en M365, la firma se actualiza en la siguiente ejecución nocturna.
