// ============================================================
//  EPSI — Innov'Minds : Réception des évaluations
//  Coller ce code dans Extensions > Apps Script du Google Sheet
// ============================================================

function doPost(e) {
  try {
    const data = JSON.parse(e.parameter.data);
    const ss   = SpreadsheetApp.getActiveSpreadsheet();

    // ── Onglet 1 : Évaluations individuelles ──
    let evalSheet = ss.getSheetByName('Évaluations');
    if (!evalSheet) {
      evalSheet = ss.insertSheet('Évaluations');
      evalSheet.appendRow([
        'Horodatage', 'Journée', 'Créneau', 'Juré', 'Projet', 'Thématique',
        'Créativité', 'Technicité', 'Design', 'Présentation', 'Aboutissement',
        'Moyenne (/5)', 'Commentaires'
      ]);
      const header = evalSheet.getRange(1, 1, 1, 13);
      header.setBackground('#2B2070').setFontColor('white').setFontWeight('bold');
      evalSheet.setFrozenRows(1);
    }

    evalSheet.appendRow([
      data.date,
      data.journee   || '',
      data.creneau   || '',
      data.juryName,
      data.projectName,
      data.thematic  || '',
      data.scores.c1,
      data.scores.c2,
      data.scores.c3,
      data.scores.c4,
      data.scores.c5,
      parseFloat(data.moyenne),
      data.comments  || ''
    ]);

    // ── Onglet 2 : Récap par projet ──
    // La moyenne générale = AVERAGEIF sur le nom du projet (colonne E)
    let recapSheet = ss.getSheetByName('Récap Projets');
    if (!recapSheet) {
      recapSheet = ss.insertSheet('Récap Projets');
      recapSheet.appendRow([
        'Projet', 'Thématique', 'Journée', 'Nb Jurés',
        'Moyenne Générale (/5)',
        'Créativité moy.', 'Technicité moy.', 'Design moy.',
        'Présentation moy.', 'Aboutissement moy.'
      ]);
      const h2 = recapSheet.getRange(1, 1, 1, 10);
      h2.setBackground('#F47B20').setFontColor('white').setFontWeight('bold');
      recapSheet.setFrozenRows(1);

      // Liste unique des projets (depuis colonne E = Projet)
      recapSheet.getRange('A2').setFormula(
        '=IFERROR(UNIQUE(FILTER(Évaluations!E2:E, Évaluations!E2:E<>"")),"")'
      );
      // Thématique du projet
      recapSheet.getRange('B2').setFormula(
        '=IF(A2="","",IFERROR(INDEX(Évaluations!F:F,MATCH(A2,Évaluations!E:E,0)),""))'
      );
      // Journée
      recapSheet.getRange('C2').setFormula(
        '=IF(A2="","",IFERROR(INDEX(Évaluations!B:B,MATCH(A2,Évaluations!E:E,0)),""))'
      );
      // Nb jurés
      recapSheet.getRange('D2').setFormula(
        '=IF(A2="","",COUNTIF(Évaluations!E:E,A2))'
      );
      // Moyenne générale (basée sur le nom du projet)
      recapSheet.getRange('E2').setFormula(
        '=IF(A2="","",ROUND(AVERAGEIF(Évaluations!E:E,A2,Évaluations!L:L),2))'
      );
      // Moyennes par critère
      recapSheet.getRange('F2').setFormula('=IF(A2="","",ROUND(AVERAGEIF(Évaluations!E:E,A2,Évaluations!G:G),2))');
      recapSheet.getRange('G2').setFormula('=IF(A2="","",ROUND(AVERAGEIF(Évaluations!E:E,A2,Évaluations!H:H),2))');
      recapSheet.getRange('H2').setFormula('=IF(A2="","",ROUND(AVERAGEIF(Évaluations!E:E,A2,Évaluations!I:I),2))');
      recapSheet.getRange('I2').setFormula('=IF(A2="","",ROUND(AVERAGEIF(Évaluations!E:E,A2,Évaluations!J:J),2))');
      recapSheet.getRange('J2').setFormula('=IF(A2="","",ROUND(AVERAGEIF(Évaluations!E:E,A2,Évaluations!K:K),2))');
    }

    return ContentService
      .createTextOutput(JSON.stringify({ success: true }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, error: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
