// Manda le notifiche della tessera fedeltà ai telefoni delle clienti.
// La chiama solo lo script del foglio Google di Laura, con il codice segreto.
// Variabili da impostare su Netlify (Impostazioni del sito → Environment variables):
//   VAPID_PUBLIC_KEY, VAPID_PRIVATE_KEY, SEGRETO_NOTIFICHE
import webpush from "web-push";

const risposta = (o, status = 200) => new Response(JSON.stringify(o), { status, headers: { "content-type": "application/json" } });

export default async (req) => {
  if (req.method !== "POST") return risposta({ ok: false, reason: "metodo" }, 405);
  const { VAPID_PUBLIC_KEY, VAPID_PRIVATE_KEY, SEGRETO_NOTIFICHE } = process.env;
  if (!VAPID_PUBLIC_KEY || !VAPID_PRIVATE_KEY || !SEGRETO_NOTIFICHE) return risposta({ ok: false, reason: "chiavi_mancanti" }, 500);

  let d;
  try { d = await req.json(); } catch { return risposta({ ok: false, reason: "formato" }, 400); }
  if (!d || d.segreto !== SEGRETO_NOTIFICHE) return risposta({ ok: false, reason: "segreto" }, 403);
  const iscrizioni = Array.isArray(d.iscrizioni) ? d.iscrizioni.slice(0, 2000) : [];
  const messaggio = JSON.stringify({
    titolo: String(d.titolo || "Le unghie di Laura").slice(0, 60),
    testo: String(d.testo || "").slice(0, 180),
    link: /^https:\/\/leunghiedilaura\.netlify\.app\//.test(d.link || "") ? d.link : "/tessera.html",
  });

  webpush.setVapidDetails("https://leunghiedilaura.netlify.app", VAPID_PUBLIC_KEY, VAPID_PRIVATE_KEY);
  let inviate = 0;
  const scadute = [];
  await Promise.all(iscrizioni.map(async ({ riga, sub }) => {
    try {
      await webpush.sendNotification(sub, messaggio, { TTL: 60 * 60 * 24 * 3 });
      inviate++;
    } catch (e) {
      if (e && (e.statusCode === 404 || e.statusCode === 410)) scadute.push(riga);
    }
  }));
  return risposta({ ok: true, inviate, scadute });
};
