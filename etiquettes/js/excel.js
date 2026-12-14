/**
 * Lecture de l'export Excel Complus (liste des numéros de série).
 * Colonnes attendues : Code, Produit, #Série, Grade, …
 */
(function (global) {
  "use strict";

  const { imeiValide } = global.EtiquettesNorm;

  function cellule(v) {
    if (v == null) return "";
    if (v instanceof Date) return v.toISOString();
    return String(v).trim();
  }

  /**
   * @param {ArrayBuffer} buf
   * @param {typeof XLSX} XLSX
   * @returns {{ appareils: Array<{code:string,description:string,imei:string,grade:string}>, avertissements: string[] }}
   */
  function lireExportComplus(buf, XLSX) {
    const wb = XLSX.read(buf, { type: "array", cellDates: true });
    const sheetName = wb.SheetNames[0];
    const sheet = wb.Sheets[sheetName];
    const raw = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });
    const avertissements = [];

    let headerIdx = -1;
    let col = { code: 0, produit: 1, serie: 2, grade: 3 };
    for (let i = 0; i < Math.min(raw.length, 30); i++) {
      const row = raw[i].map((c) => cellule(c).toLowerCase());
      const joined = row.join("|");
      if (
        (joined.includes("produit") || joined.includes("code")) &&
        (joined.includes("série") || joined.includes("serie") || joined.includes("#série") || joined.includes("#serie"))
      ) {
        headerIdx = i;
        row.forEach((h, idx) => {
          const n = h.replace(/\s/g, "");
          if (n === "code") col.code = idx;
          if (n === "produit" || n === "description") col.produit = idx;
          if (n.includes("serie") || n.includes("série") || n === "#série" || n === "#serie" || n === "imei") {
            col.serie = idx;
          }
          if (n === "grade") col.grade = idx;
        });
        // also match with accents stripped via includes
        raw[i].forEach((h, idx) => {
          const t = cellule(h).toLowerCase();
          if (t.includes("série") || t.includes("serie")) col.serie = idx;
          if (t === "grade") col.grade = idx;
          if (t === "produit") col.produit = idx;
          if (t.trim() === "code" || t.trim() === "code") col.code = idx;
        });
        break;
      }
    }

    if (headerIdx < 0) {
      throw new Error(
        "En-tête Complus introuvable (attendu : Code, Produit, #Série, Grade)."
      );
    }

    const appareils = [];
    const vus = new Set();
    for (let i = headerIdx + 1; i < raw.length; i++) {
      const row = raw[i];
      const code = cellule(row[col.code]);
      const description = cellule(row[col.produit]);
      let imei = cellule(row[col.serie]).replace(/\s/g, "");
      const grade = cellule(row[col.grade]);

      if (!code && !description && !imei) continue;
      if (/^sommaire$/i.test(code) || /^code$/i.test(code)) break;
      if (!description) continue;

      if (!imeiValide(imei)) {
        avertissements.push("Ligne " + (i + 1) + " : IMEI invalide « " + imei + " » (15 chiffres requis) — ignoré.");
        continue;
      }
      if (vus.has(imei)) {
        avertissements.push("IMEI en double dans le fichier : " + imei + " — une seule entrée conservée.");
        continue;
      }
      vus.add(imei);
      appareils.push({
        code,
        description: description.toUpperCase(),
        imei,
        grade,
      });
    }

    if (!appareils.length) {
      throw new Error("Aucun appareil valide trouvé dans le fichier Excel.");
    }
    return { appareils, avertissements };
  }

  global.EtiquettesExcel = { lireExportComplus };
})(typeof window !== "undefined" ? window : globalThis);
