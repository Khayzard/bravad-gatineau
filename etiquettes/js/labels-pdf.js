/**
 * Génération PDF Avery 5160 + page de calibration.
 * Mesures alignées sur etiquettes.py (reportlab / gabarit Avery).
 */
(function (global) {
  "use strict";

  const { formatPrix } = global.EtiquettesNorm;

  const PT = 1;
  const IN = 72 * PT;
  const CM = IN / 2.54;

  const PAGE_W = 8.5 * IN;
  const PAGE_H = 11 * IN;
  const COLONNES = 3;
  const RANGEES = 10;
  const PAR_FEUILLE = COLONNES * RANGEES;
  const MARGE_HAUT = 0.5 * IN;
  const MARGE_GAUCHE = 0.1875 * IN;
  const ETIQ_L = 2.625 * IN;
  const ETIQ_H = 1.0 * IN;
  const PAS_H = 2.75 * IN;
  const PAS_V = 1.0 * IN;

  const DEFAULT_PRINT = {
    scaleX: 1.0345,
    scaleY: 1.045,
    offsetXcm: -0.48,
    offsetYcm: -0.71,
  };

  /** Coin haut-gauche de l'étiquette (index 0..29), avant correction. */
  function positionTopLeft(index0) {
    const col = index0 % COLONNES;
    const rang = Math.floor(index0 / COLONNES);
    return {
      x: MARGE_GAUCHE + col * PAS_H,
      y: MARGE_HAUT + rang * PAS_V,
    };
  }

  function corriger(x, yTop, conf) {
    const ox = (conf.offsetXcm || 0) * CM;
    const oy = (conf.offsetYcm || 0) * CM;
    return {
      x: x * conf.scaleX + ox,
      y: yTop * conf.scaleY + oy,
    };
  }

  function measureTextWidth(doc, text, fontSize) {
    return (doc.getStringUnitWidth(text) * fontSize) / doc.internal.scaleFactor;
  }

  function dessinerContour(doc, index0, conf) {
    const p = positionTopLeft(index0);
    const c = corriger(p.x, p.y, conf);
    doc.setDrawColor(150);
    doc.setLineWidth(0.3);
    doc.setLineDashPattern([1, 2], 0);
    doc.roundedRect(c.x, c.y, ETIQ_L * conf.scaleX, ETIQ_H * conf.scaleY, 4, 4, "S");
    doc.setLineDashPattern([], 0);
  }

  function barcodeDataUrl(imei, barHeightPt) {
    const canvas = document.createElement("canvas");
    // Modules assez larges pour rester lisibles après réduction PDF / impression.
    JsBarcode(canvas, imei, {
      format: "CODE128",
      displayValue: false,
      margin: 10,
      width: 2,
      height: Math.max(40, Math.round(barHeightPt * 1.5)),
      background: "#ffffff",
      lineColor: "#000000",
    });
    return {
      url: canvas.toDataURL("image/png", 0.92),
      w: canvas.width,
      h: canvas.height,
    };
  }

  function dessinerEtiquette(doc, index0, e, conf) {
    const p = positionTopLeft(index0);
    const c = corriger(p.x, p.y, conf);
    const sx = conf.scaleX;
    const sy = conf.scaleY;
    const w = ETIQ_L * sx;
    const h = ETIQ_H * sy;
    const cx = c.x + w / 2;
    const marge = 4 * sx;

    // Description centrée en haut (comme drawCentredString du script Python)
    let taille = 8;
    doc.setFont("helvetica", "bold");
    const desc = String(e.description || "").toUpperCase();
    while (taille > 3 && measureTextWidth(doc, desc, taille) > w - 2 * marge) {
      taille -= 0.25;
    }
    doc.setFontSize(taille);
    const descY = c.y + (4 + taille * 0.8) * sy;
    doc.text(desc, cx, descY, { align: "center", baseline: "alphabetic" });

    // Code-barres Code 128
    const barH = 31 * sy;
    const barMaxW = w - 4 * sx;
    const bc = barcodeDataUrl(e.imei, 31);
    // Largeur PDF : contenir le Code 128 avec quiet zone
    let bcW = Math.min(barMaxW, (bc.w / bc.h) * barH);
    if (bcW > barMaxW) bcW = barMaxW;
    const bcH = barH;
    const bcX = cx - bcW / 2;
    // Python : bc.drawOn(..., y + 23.5) avec y = bas étiquette → haut barre ≈ 17.5 pt du haut
    const bcY = c.y + (ETIQ_H - 23.5 - 31) * sy;
    doc.addImage(bc.url, "PNG", bcX, bcY, bcW, bcH);

    // IMEI sous le code-barres
    doc.setFont("helvetica", "normal");
    doc.setFontSize(6.5);
    const imeiY = c.y + (ETIQ_H - 15.5) * sy;
    doc.text(e.imei, cx, imeiY, { align: "center", baseline: "alphabetic" });

    // Prix bas droite (absent si sans prix)
    if (e.prix != null && e.prix !== "" && !(typeof e.modePrix === "string" && e.modePrix === "sans")) {
      const prixTxt = formatPrix(e.prix);
      doc.setFont("helvetica", "bold");
      doc.setFontSize(9);
      const prixY = c.y + (ETIQ_H - 4.5) * sy;
      doc.text(prixTxt, c.x + w - 6 * sx, prixY, { align: "right", baseline: "alphabetic" });
    }
  }

  /**
   * @param {Array<{description:string,imei:string,prix:number|null}>} etiquettes
   * @param {{ debut:number, contour:boolean, print: object }} opts
   *   debut : 1..30 (1 = haut gauche)
   */
  function genererPdfEtiquettes(etiquettes, opts) {
    const debut = Math.min(30, Math.max(1, opts.debut | 0 || 1));
    const contour = !!opts.contour;
    const conf = Object.assign({}, DEFAULT_PRINT, opts.print || {});
    const doc = new jspdf.jsPDF({
      orientation: "portrait",
      unit: "pt",
      format: "letter",
    });
    doc.setProperties({ title: "Étiquettes Avery 5160 — Bravad Gatineau" });

    let idx = debut - 1; // index absolu depuis le début de la 1re feuille
    let firstPage = true;
    let countOnPage = 0;

    function ensurePageForSlot(slotAbs) {
      const pageIndex = Math.floor(slotAbs / PAR_FEUILLE);
      const current = doc.internal.getNumberOfPages() - 1;
      while (current < pageIndex) {
        // handled below
        break;
      }
    }

    let pageSlots = []; // {slot0, e} for current page
    const pages = [];

    for (const e of etiquettes) {
      const slotOnSheet = idx % PAR_FEUILLE;
      if (pageSlots.length === 0) {
        // starting a page — if first page, slots before debut are empty by construction
      }
      pageSlots.push({ i: slotOnSheet, e });
      idx += 1;
      if (idx % PAR_FEUILLE === 0) {
        pages.push(pageSlots);
        pageSlots = [];
      }
    }
    if (pageSlots.length || !pages.length) pages.push(pageSlots);

    pages.forEach((p, pi) => {
      if (pi > 0) doc.addPage();
      if (contour) {
        for (let i = 0; i < PAR_FEUILLE; i++) dessinerContour(doc, i, conf);
      }
      for (const { i, e } of p) {
        dessinerEtiquette(doc, i, e, conf);
      }
    });

    return doc;
  }

  /** Cadre 18×24 cm à 2 cm de la gauche et du haut (avec mêmes corrections). */
  function genererPdfCalibration(opts) {
    const conf = Object.assign({}, DEFAULT_PRINT, opts.print || {});
    const doc = new jspdf.jsPDF({
      orientation: "portrait",
      unit: "pt",
      format: "letter",
    });
    doc.setProperties({ title: "Calibration impression — Bravad Gatineau" });

    const x0 = 2 * CM;
    const y0 = 2 * CM;
    const w = 18 * CM;
    const h = 24 * CM;
    const c = corriger(x0, y0, conf);
    doc.setDrawColor(0);
    doc.setLineWidth(1);
    doc.rect(c.x, c.y, w * conf.scaleX, h * conf.scaleY);

    doc.setFont("helvetica", "normal");
    doc.setFontSize(10);
    doc.text(
      "Cadre de calibration 18 × 24 cm (origine 2 cm du coin haut-gauche).",
      36,
      28
    );
    doc.text(
      "Imprimer à « Taille réelle / 100 % » — jamais « Ajuster à la page ».",
      36,
      42
    );
    doc.setFontSize(9);
    doc.text(
      "Échelle X " +
        conf.scaleX +
        " · Y " +
        conf.scaleY +
        " · Décalage X " +
        conf.offsetXcm +
        " cm · Y " +
        conf.offsetYcm +
        " cm",
      36,
      PAGE_H - 28
    );
    return doc;
  }

  global.EtiquettesPdf = {
    PAR_FEUILLE,
    COLONNES,
    RANGEES,
    DEFAULT_PRINT,
    positionTopLeft,
    genererPdfEtiquettes,
    genererPdfCalibration,
    IN,
    CM,
  };
})(typeof window !== "undefined" ? window : globalThis);
