/**
 * Parse la grille de prix PDF (2 colonnes × A/B/C/D/Défectueux/Neuf)
 * et rapproche description + grade → prix.
 *
 * pdf.js fragmente le texte : on sépare modèle / prix par position X dans chaque colonne.
 */
(function (global) {
  "use strict";

  const { normaliser, contient, estSansPrix, normGrade } = global.EtiquettesNorm;

  const SKIP = new Set([
    "MODELE",
    "A",
    "B",
    "C",
    "D",
    "DEFECTUEUX",
    "NEUF",
    "PRIX DE VENTE USAGES",
    "APPLE",
    "ANDROID",
    "SAMSUNG GALAXY",
    "GOOGLE",
    "MOTOROLA",
    "SAMSUNG GALAXY NOTE",
  ]);

  function clusterY(items, tol) {
    const sorted = items.slice().sort((a, b) => b.y - a.y || a.x - b.x);
    const clusters = [];
    for (const it of sorted) {
      if (clusters.length && Math.abs(clusters[clusters.length - 1][0].y - it.y) <= tol) {
        clusters[clusters.length - 1].push(it);
      } else {
        clusters.push([it]);
      }
    }
    return clusters;
  }

  function joinItems(items) {
    return items
      .slice()
      .sort((a, b) => a.x - b.x)
      .map((c) => c.t)
      .join(" ")
      .replace(/\s+/g, " ")
      .trim();
  }

  /** Parse « 1 070 $ 455 $ … » → nombres (section prix seulement). */
  function parsePrices(priceText) {
    const vals = [];
    const re = /(\d{1,3}(?:[ \u00a0]\d{3})+|\d+)\s*\$/g;
    let m;
    while ((m = re.exec(priceText))) {
      vals.push(Number(m[1].replace(/[\s\u00a0]/g, "")));
    }
    return vals;
  }

  function parseItemsToRows(items) {
    const rows = [];
    // Deux colonnes du PDF paysage Letter ; seuil X des prix dans chaque colonne.
    const cols = [
      { xmin: 0, xmax: 350, priceX: 100 },
      { xmin: 350, xmax: 2000, priceX: 410 },
    ];

    for (const col of cols) {
      const side = items.filter((i) => i.x >= col.xmin && i.x < col.xmax);
      let currentModel = null;

      for (const cluster of clusterY(side, 2.5)) {
        const sorted = cluster
          .filter((c) => c.t != null && String(c.t).length)
          .slice()
          .sort((a, b) => a.x - b.x);

        const modelItems = sorted.filter((i) => i.x < col.priceX && !String(i.t).includes("$"));
        const priceItems = sorted.filter((i) => i.x >= col.priceX || String(i.t).includes("$"));
        const modelPart = joinItems(modelItems);
        const priceText = joinItems(priceItems);
        const allp = parsePrices(priceText);

        if (!modelPart && !allp.length) continue;
        const skipKey = normaliser(modelPart || joinItems(sorted));
        if (SKIP.has(skipKey)) continue;
        if (/^ENTREE/.test(skipKey) || /^DATE\b/.test(skipKey)) continue;

        const capOnly = /^(64|128|256|512)\s*GB$/i.test(modelPart);

        if (capOnly && currentModel && allp.length >= 6) {
          const [A, B, C, D, Df, N] = allp;
          rows.push({
            modele: normaliser(currentModel),
            capacite: normaliser(modelPart),
            A,
            B,
            C,
            D,
            DEFECTUEUX: Df,
            NEUF: N,
          });
          continue;
        }

        if (allp.length >= 6 && modelPart && !capOnly) {
          let modele = modelPart;
          let cap = "";
          const cm = modele.match(/\((\d+\s*GB)\)/i);
          if (cm) {
            cap = normaliser(cm[1]);
            modele = modele.replace(/\([^)]*\)/g, "").trim();
          }
          const [A, B, C, D, Df, N] = allp;
          rows.push({
            modele: normaliser(modele),
            capacite: cap,
            A,
            B,
            C,
            D,
            DEFECTUEUX: Df,
            NEUF: N,
          });
          continue;
        }

        if (!allp.length && modelPart && modelPart.length < 40) {
          currentModel = modelPart;
        }
      }
    }
    return rows;
  }

  async function chargerGrilleDepuisPdf(arrayBuffer, pdfjsLib) {
    const doc = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
    const rows = [];
    for (let p = 1; p <= doc.numPages; p++) {
      const page = await doc.getPage(p);
      const tc = await page.getTextContent();
      const items = tc.items
        .filter((it) => it.str != null && it.str.length)
        .map((it) => ({
          x: it.transform[4],
          y: it.transform[5],
          t: it.str,
          w: it.width || 0,
        }));
      rows.push(...parseItemsToRows(items));
    }
    return { rows, pages: doc.numPages };
  }

  function chercherPrix(rows, description, grade) {
    if (estSansPrix(grade, description)) {
      return { prix: null, statut: "sans_prix" };
    }
    const d = normaliser(description);
    const g = normGrade(grade);
    let cand = rows.filter(
      (r) => contient(d, r.modele) && (!r.capacite || contient(d, r.capacite))
    );
    if (!cand.length) {
      return {
        prix: null,
        statut: "introuvable",
        raison: "aucun modèle de la grille ne correspond",
      };
    }
    const mlen = Math.max(...cand.map((r) => r.modele.length));
    cand = cand.filter((r) => r.modele.length === mlen);
    const clen = Math.max(...cand.map((r) => (r.capacite || "").length));
    cand = cand.filter((r) => (r.capacite || "").length === clen);

    if (!g || !/^[ABCD]$/.test(g)) {
      return {
        prix: null,
        statut: "introuvable",
        raison: g
          ? "grade non utilisable pour la grille (« " + grade + " »)"
          : "grade manquant",
      };
    }

    const prixSet = new Set(cand.map((r) => r[g]).filter((p) => p != null));
    if (prixSet.size === 0) {
      return {
        prix: null,
        statut: "introuvable",
        raison: "pas de prix pour le grade « " + g + " »",
      };
    }
    if (prixSet.size > 1) {
      return {
        prix: null,
        statut: "ambigu",
        raison: "plusieurs prix possibles pour ce modèle/grade",
      };
    }
    return { prix: [...prixSet][0], statut: "ok", modele: cand[0].modele, grade: g };
  }

  global.EtiquettesGrille = {
    chargerGrilleDepuisPdf,
    parseItemsToRows,
    chercherPrix,
  };
})(typeof window !== "undefined" ? window : globalThis);
