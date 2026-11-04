// E-mail to the users (nodemailer).  The settings come from the environment (SMTP_HOST, SMTP_PORT, SMTP_SECURE,
// SMTP_USER, SMTP_PASS, SMTP_FROM; .env is loaded by the caller) or are given as an object (the install wizard tests
// them before they are saved).  Without a host nothing can be sent: `configured()` is false and sending throws, so
// the caller shows the password to the administrator instead.

export const SMTP_KEYS = ["SMTP_HOST", "SMTP_PORT", "SMTP_SECURE", "SMTP_USER", "SMTP_PASS", "SMTP_FROM"];

/** { host, port, secure, user, pass, from } from the environment. */
export const settingsFromEnv = () => ({
  host: process.env.SMTP_HOST || "", port: Number(process.env.SMTP_PORT || 587), secure: process.env.SMTP_SECURE === "true",
  user: process.env.SMTP_USER || "", pass: process.env.SMTP_PASS || "", from: process.env.SMTP_FROM || "",
});
export const configured = () => !!process.env.SMTP_HOST;

const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;");

/** Sends `{ to, subject, lines }` as a plain-text and an HTML message (a bare one-line text is what outgoing spam
 *  filters dislike most).  The sender is SMTP_FROM, else the SMTP user's own address. */
async function send(settings, { to, subject, lines }) {
  if (!settings.host) throw new Error("E-posta ayarlı değil (.env: SMTP_HOST).");
  const { default: nodemailer } = await import("nodemailer");
  const transport = nodemailer.createTransport({
    host: settings.host, port: Number(settings.port || 587), secure: settings.secure === true || settings.secure === "true",
    auth: settings.user ? { user: settings.user, pass: settings.pass || "" } : undefined,
  });
  const text = ["Merhaba,", "", ...lines, "", "Bu ileti XKT görüntüleyici tarafından gönderildi; yanıtlamanız gerekmez."].join("\n");
  const html = `<div style="font: 14px/1.5 'Segoe UI', Arial, sans-serif; color: #222"><p>Merhaba,</p>${
    lines.map((l) => (l === "" ? "" : `<p style="margin: 0 0 6px">${esc(l)}</p>`)).join("")
  }<p style="color: #777; margin-top: 16px">Bu ileti XKT görüntüleyici tarafından gönderildi; yanıtlamanız gerekmez.</p></div>`;
  await transport.sendMail({ from: settings.from || settings.user, to, subject, text, html });
}

/** Sends the user name and password to `to`.  `reason`: "created" (a new account) or "reset" (a new password).
 *  `siteUrl` is the viewer's address shown in the mail. */
export async function sendCredentials({ to, username, password, siteUrl, reason }, settings = settingsFromEnv()) {
  if (!to) throw new Error("Kullanıcının e-posta adresi yok.");
  const created = reason === "created";
  await send(settings, {
    to,
    subject: created ? "XKT görüntüleyici hesabınız" : "XKT görüntüleyici: yeni parolanız",
    lines: [
      created ? "XKT görüntüleyici için adınıza bir hesap açıldı." : "XKT görüntüleyici hesabınızın parolası yenilendi.",
      "",
      `Adres: ${siteUrl}`,
      `Kullanıcı adı: ${username}`,
      `Parola: ${password}`,
      "",
      "Giriş yaptıktan sonra sol üstteki hesap düğmesinden parolanızı değiştirebilirsiniz.",
    ],
  });
}

/** A test message with the given settings (the install wizard). */
export async function sendTest(settings, to) {
  if (!to) throw new Error("Deneme e-postası için bir adres yazın.");
  await send(settings, {
    to, subject: "XKT görüntüleyici: e-posta ayarı denemesi",
    lines: ["Bu bir deneme iletisidir: XKT görüntüleyici kurulumunda girilen e-posta ayarları çalışıyor.",
            `Sunucu: ${settings.host}:${settings.port || 587}${settings.user ? `, hesap: ${settings.user}` : ", kimlik doğrulamasız"}`],
  });
}
