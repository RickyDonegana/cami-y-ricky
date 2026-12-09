// Manifiesto de la app con el código de cada invitado, para que la app instalada
// sepa quién es (sobre todo en iPhone, donde la app no comparte datos con Safari).
import fs from "node:fs";
import path from "node:path";

export default function handler(req, res) {
  const base = JSON.parse(fs.readFileSync(path.join(process.cwd(), "public", "manifest.webmanifest"), "utf8"));
  const codigo = String((req.query && req.query.i) || "");
  const previa = req.query && req.query.p === "1" ? "&vista=previa" : "";
  if (/^[A-Za-z0-9]{6}$/.test(codigo)) base.start_url = "/?app=1" + previa + "&i=" + codigo;
  else if (previa) base.start_url = "/?app=1" + previa;
  res.setHeader("Content-Type", "application/manifest+json; charset=utf-8");
  res.setHeader("Cache-Control", "public, max-age=3600");
  res.status(200).send(JSON.stringify(base));
}
