<!DOCTYPE html>
<html lang="fr">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Cabinet 2AàZ — Conformité LBC/FT/FP</title>
<link href="https://fonts.googleapis.com/css2?family=Playfair+Display:wght@600;700&family=DM+Sans:wght@300;400;500;600&family=DM+Mono:wght@400;500&display=swap" rel="stylesheet">
<link rel="stylesheet" href="styles.css">
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js"></script>
<script src="https://unpkg.com/docx@8.5.0/build/index.js"></script>
</head>
<body>
<div class="app">

<aside class="sidebar">
  <div class="brand">
    <div class="brand-name">2AàZ</div>
    <div class="brand-sub">Conformité LBC / FT / FP</div>
  </div>
  <nav class="sidenav">
    <div class="nav-section">Dossier</div>
    <div class="nav-item active" data-panel="dashboard" onclick="showPanel('dashboard')">
      <span class="nav-icon">⊞</span> Tableau de bord
    </div>
    <div class="nav-item" data-panel="kyc" onclick="showPanel('kyc')">
      <span class="nav-icon">🪪</span> Formulaire KYC
    </div>
    <div class="nav-item" data-panel="base" onclick="showPanel('base')">
      <span class="nav-icon">🗄️</span> Base dossiers
    </div>
    <div class="nav-section">Analyse</div>
    <div class="nav-item" data-panel="activite" onclick="showPanel('activite')">
      <span class="nav-icon">🏭</span> Activité &amp; Carto Risques
    </div>
    <div class="nav-item" data-panel="questionnaire" onclick="showPanel('questionnaire')">
      <span class="nav-icon">📋</span> Acceptation Mission
    </div>
    <div class="nav-item" data-panel="ethique" onclick="showPanel('ethique')">
      <span class="nav-icon">⚖️</span> Indépendance &amp; Éthique
    </div>
    <div class="nav-section">Conformité</div>
    <div class="nav-item" data-panel="sanctions" onclick="showPanel('sanctions')">
      <span class="nav-icon">🔍</span> Vérif. Sanctions
    </div>
    <div class="nav-item" data-panel="export" onclick="showPanel('export')">
      <span class="nav-icon">📤</span> Export &amp; Dossier
    </div>
  </nav>
  <div style="padding:10px 14px;border-top:1px solid rgba(255,255,255,.08);">
    <button onclick="saveDossier()" style="width:100%;background:var(--gold);color:var(--navy);border:none;border-radius:7px;padding:9px;font-family:inherit;font-size:12px;font-weight:700;cursor:pointer;display:flex;align-items:center;justify-content:center;gap:6px;margin-bottom:7px;">
      💾 Sauvegarder + PDF
    </button>
    <button onclick="document.getElementById('loadDossierInput').click()" style="width:100%;background:rgba(255,255,255,.08);color:rgba(255,255,255,.7);border:1px solid rgba(255,255,255,.15);border-radius:7px;padding:9px;font-family:inherit;font-size:12px;font-weight:600;cursor:pointer;display:flex;align-items:center;justify-content:center;gap:6px;">
      📂 Importer ancien JSON
    </button>
    <input type="file" id="loadDossierInput" accept=".json" style="display:none" onchange="loadDossier(this)">
    <div id="driveHint" style="font-size:9px;color:rgba(255,255,255,.28);margin-top:8px;text-align:center;line-height:1.5;">
      Le dossier est enregistré<br>dans la base locale + PDF
    </div>
  </div>
  <div class="sidefooter">
    OEC-CI · CENTIF · ONU 1267/2253<br>
    Loi CI 2016-992 · v3.0 · 2025
    <div class="db-info">Base : <strong id="dbCount">326 entrées</strong><br>
    <span id="dbDateMaj" class="muted">Fichier d'origine</span></div>
  </div>
</aside>

<div class="main">
  <div class="topbar">
    <div class="topbar-title" id="topTitle">Tableau de bord</div>
    <div class="topbar-meta">
      <span id="clientTopbar" class="muted small">Aucun dossier ouvert</span>
      <span class="mono small" id="topDate"></span>
    </div>
  </div>
  <div class="content">

  <!-- ══════════ DASHBOARD ══════════ -->
  <div class="panel active" id="panel-dashboard">
    <div class="kpi-row">
      <div class="kpi"><div class="kpi-val" id="kKyc">—</div><div class="kpi-lbl">KYC</div></div>
      <div class="kpi"><div class="kpi-val" id="kCarto">—</div><div class="kpi-lbl">Carto Risques</div></div>
      <div class="kpi"><div class="kpi-val" id="kMission">—</div><div class="kpi-lbl">Mission</div></div>
      <div class="kpi"><div class="kpi-val" id="kEthique" style="color:var(--g3)">—</div><div class="kpi-lbl">Indépendance</div></div>
      <div class="kpi"><div class="kpi-val" id="kRisque" style="color:var(--g3)">—</div><div class="kpi-lbl">Niveau risque</div></div>
      <div class="kpi"><div class="kpi-val" id="kVerif">0</div><div class="kpi-lbl">Vérifications</div></div>
    </div>
    <div class="card">
      <div class="card-head"><h3>📌 Procédure LBC/FT/FP — Guide de saisie</h3></div>
      <div class="card-body">
        <div class="steps" id="stepBar">
          <div class="step active" id="s-kyc"><div class="step-dot">1</div><div class="step-lbl">KYC</div></div>
          <div class="step" id="s-carto"><div class="step-dot">2</div><div class="step-lbl">Activité &amp; Carto</div></div>
          <div class="step" id="s-quest"><div class="step-dot">3</div><div class="step-lbl">Mission</div></div>
          <div class="step" id="s-ethique"><div class="step-dot">4</div><div class="step-lbl">Éthique</div></div>
          <div class="step" id="s-sanc"><div class="step-dot">5</div><div class="step-lbl">Sanctions</div></div>
          <div class="step" id="s-exp"><div class="step-dot">6</div><div class="step-lbl">Export</div></div>
        </div>
        <div class="alert alert-info">
          <span class="alert-icon">ℹ️</span>
          <div><strong>5 étapes dans l'ordre :</strong> KYC → Activité &amp; Cartographie des risques → Questionnaire d'acceptation → Vérification sanctions → Export du dossier complet.</div>
        </div>
        <div class="alert alert-warn mb0">
          <span class="alert-icon">⚠️</span>
          <div><strong>Approche Basée sur les Risques (ABR) — GAFI Rec. 1 &amp; 10</strong> — La cartographie des risques est obligatoire pour documenter et justifier votre évaluation. Elle conditionne l'intensité des mesures de vigilance appliquées.</div>
        </div>
      </div>
    </div>
    <!-- RAPPORT DE SYNTHESE -->
    <div class="card">
      <div class="card-head"><h3>📊 Rapport de Synthèse — Dossier en cours</h3><span class="badge" id="synthBadge">En cours</span></div>
      <div class="card-body">
        <div id="synthProgress" style="margin-bottom:14px">
          <div class="sp-header">
            <span class="sp-title">Complétude du dossier</span>
            <span class="sp-pct" id="synthPct">0%</span>
          </div>
          <div class="sp-bar-wrap"><div class="sp-bar" id="synthBar" style="width:0%"></div></div>
          <div class="sp-steps">
            <div class="sp-step" id="sp-kyc" title="KYC"></div>
            <div class="sp-step" id="sp-carto" title="Cartographie"></div>
            <div class="sp-step" id="sp-quest" title="Questionnaire"></div>
            <div class="sp-step" id="sp-sanc" title="Sanctions"></div>
          </div>
        </div>
        <div id="synthRiskBadge" class="synth-risk-badge srb-low" style="display:none">
          <div>
            <div class="srb-val" id="synthRiskVal">—</div>
            <div class="srb-sub" id="synthRiskSub">Risque retenu (ABR)</div>
          </div>
          <div style="font-size:11px;color:var(--g4);border-left:1px solid var(--g2);padding-left:12px">
            Score : <strong id="synthScore">—</strong>/100<br>
            Vigilance : <strong id="synthVigilance">—</strong><br>
            Révision : <strong id="synthPeriode">—</strong>
          </div>
        </div>
        <div class="synth-grid">
          <div class="synth-block">
            <h4>🪪 Identité Client</h4>
            <div id="synthIdentite"></div>
          </div>
          <div class="synth-block">
            <h4>🏭 Activité</h4>
            <div id="synthActivite"></div>
          </div>
          <div class="synth-block">
            <h4>📋 Mission</h4>
            <div id="synthMission"></div>
          </div>
          <div class="synth-block">
            <h4>🔍 Sanctions</h4>
            <div id="synthSanctions"></div>
          </div>
        </div>
      </div>
    </div>

    <!-- ALERTES CROISÉES -->
    <div class="card">
      <div class="card-head">
        <h3>🚨 Alertes de Conformité — Analyse Croisée</h3>
        <span class="badge pulse" id="alertBadge" style="display:none">0</span>
      </div>
      <div class="card-body" id="alertBox">
        <div class="no-alerts">Renseignez le dossier pour voir les alertes automatiques</div>
      </div>
    </div>

    <!-- MESURES ONU -->
    <div class="card">
      <div class="card-head"><h3>📜 Mesures de sanctions applicables — ONU Rés. 2734 (2024)</h3></div>
      <div class="card-body" id="measuresBox"></div>
    </div>
  </div>

  <!-- ══════════ KYC ══════════ -->
  <div class="panel" id="panel-kyc">
    <div class="card">
      <div class="card-head"><h3>🪪 Formulaire KYC — Connaissance Client</h3><span class="badge">OEC / OEC-CI 2025</span></div>
      <div class="card-body">
        <div class="alert alert-info mb0"><span class="alert-icon">ℹ️</span><div>Conforme au modèle type de collecte LBC/FT/FP de l'Ordre des Experts-Comptables (Septembre 2025).</div></div>
      </div>
    </div>
    <div class="card">
      <div class="card-head"><h3>📁 Informations d'ouverture du dossier</h3></div>
      <div class="card-body">
        <div class="grid3">
          <div class="field"><label>Réf. Dossier</label><input type="text" id="refDossier" placeholder="Ex: 2025-001"></div>
          <div class="field"><label>Date d'ouverture</label><input type="date" id="dateOuverture"></div>
          <div class="field"><label>Cabinet</label><input type="text" id="nomCabinet" value="Cabinet 2AàZ"></div>
          <div class="field"><label>Nature de la mission</label>
            <select id="natureMission" onchange="syncMission()">
              <option value="">— Sélectionner —</option>
              <option>Commissariat aux comptes</option>
              <option>Expertise comptable</option>
              <option>Conseil</option>
              <option>Formation</option>
            </select>
          </div>
          <div class="field"><label>Durée prévue</label><input type="text" id="dureeMission" placeholder="Ex: 12 mois"></div>
          <div class="field"><label>Flux annuels estimés (XOF)</label><input type="text" id="fluxAnnuels" class="mono" placeholder="Ex: 50 000 000"></div>
          <div class="field"><label>Canal d'entrée en relation</label>
            <select id="canalRelation"><option>Présence physique</option><option>Visioconférence</option><option>Prestataire d'identification</option><option>Autre</option></select>
          </div>
          <div class="field"><label>Type de client</label>
            <select id="typeClient" onchange="toggleType()"><option value="PP">Personne physique (PP)</option><option value="PM">Personne morale / Association (PM)</option></select>
          </div>
          <div class="field"><label>Agit pour son propre compte ?</label>
            <select id="propreCompte"><option>Oui – pour son propre compte</option><option>Non – pour le compte d'un tiers</option></select>
          </div>
        </div>
      </div>
    </div>
    <div class="card" id="secPP">
      <div class="card-head"><h3>👤 Personne Physique — Identification</h3></div>
      <div class="card-sub">Section 3 – Identité légale et origine des fonds</div>
      <div class="card-body">
        <div class="grid2">
          <div class="field"><label>Nom / Prénoms</label><input type="text" id="ppNom" oninput="updateTopClient()"></div>
          <div class="field"><label>Nom de naissance</label><input type="text" id="ppNomNais"></div>
          <div class="field"><label>Date de naissance</label><input type="date" id="ppDDN"></div>
          <div class="field"><label>Lieu de naissance</label><input type="text" id="ppLieu"></div>
          <div class="field"><label>Nationalité(s)</label><input type="text" id="ppNat"></div>
          <div class="field"><label>NNI</label><input type="text" id="ppNNI" class="mono"></div>
          <div class="field"><label>NIF</label><input type="text" id="ppNIF" class="mono"></div>
          <div class="field"><label>Pays de résidence</label><input type="text" id="ppPaysRes" placeholder="Côte d'Ivoire"></div>
          <div class="field full"><label>Adresse principale</label><input type="text" id="ppAdresse"></div>
          <div class="field"><label>Téléphone</label><input type="tel" id="ppTel"></div>
          <div class="field"><label>Email</label><input type="email" id="ppEmail"></div>
          <div class="field"><label>Profession</label><input type="text" id="ppProf"></div>
          <div class="field"><label>Secteur d'activité</label><input type="text" id="ppSect"></div>
          <div class="field"><label>Source principale des fonds</label>
            <select id="ppFonds"><option>Salaire</option><option>Revenus d'activité</option><option>Épargne</option><option>Héritage</option><option>Dividendes</option><option>Cession d'actifs</option><option>Autre</option></select>
          </div>
        </div>
        <div class="sep"><div class="sep-line"></div><div class="sep-label">Pièce d'identité</div><div class="sep-line"></div></div>
        <div class="grid3">
          <div class="field"><label>Type de pièce</label><select id="ppPIType"><option>CNI</option><option>Passeport</option><option>Titre de séjour</option><option>Autre</option></select></div>
          <div class="field"><label>Numéro</label><input type="text" id="ppPINum" class="mono"></div>
          <div class="field"><label>Pays émetteur</label><input type="text" id="ppPIPays"></div>
          <div class="field"><label>Date d'émission</label><input type="date" id="ppPIEmis"></div>
          <div class="field"><label>Date d'expiration</label><input type="date" id="ppPIExp"></div>
        </div>
      </div>
    </div>
    <div class="card" id="secPM" style="display:none">
      <div class="card-head"><h3>🏢 Personne Morale — Identification</h3></div>
      <div class="card-sub">Section 4 – Identification de la structure juridique</div>
      <div class="card-body">
        <div class="grid2">
          <div class="field"><label>Dénomination sociale</label><input type="text" id="pmDenom" oninput="updateTopClient()"></div>
          <div class="field"><label>Forme juridique</label><select id="pmForme"><option>SARL</option><option>SA</option><option>SAS</option><option>SNC</option><option>Association</option><option>ONG</option><option>Autre</option></select></div>
          <div class="field"><label>Numéro RCCM</label><input type="text" id="pmRCCM" class="mono"></div>
          <div class="field"><label>Pays d'immatriculation</label><input type="text" id="pmPays"></div>
          <div class="field"><label>Date de création</label><input type="date" id="pmDateCrea"></div>
          <div class="field"><label>Activité / Code NAEMA</label><input type="text" id="pmActivite"></div>
          <div class="field full"><label>Adresse du siège</label><input type="text" id="pmAdresse"></div>
          <div class="field"><label>Dirigeants (Nom – Fonction)</label><textarea id="pmDirigs" rows="2"></textarea></div>
          <div class="field"><label>Actionnaires ≥ 25 % (Nom – %)</label><textarea id="pmActios" rows="2"></textarea></div>
          <div class="field full"><label>Source des fonds</label><input type="text" id="pmFonds"></div>
        </div>
      </div>
    </div>
    <div class="card">
      <div class="card-head"><h3>👥 Bénéficiaires Effectifs (BE ≥ 25 %)</h3>
        <button class="btn btn-gold btn-sm" onclick="addBE()" style="margin-left:auto">＋ Ajouter un BE</button>
      </div>
      <div class="card-body" id="beBox">
        <p class="muted small" id="beEmpty">Aucun bénéficiaire effectif déclaré.</p>
      </div>
    </div>
    <div class="card">
      <div class="card-head"><h3>🏛️ PPE &amp; Recours aux Espèces</h3></div>
      <div class="card-body">
        <div class="grid2">
          <div class="field"><label>Statut PPE</label><select id="ppeStatut"><option>Non PPE</option><option>PPE nationale</option><option>PPE étrangère</option><option>Organisation internationale</option></select></div>
          <div class="field"><label>Fonction / Période (si PPE)</label><input type="text" id="ppeFonc"></div>
          <div class="field">
  <label>Décision PPE
    <span style="display:inline-block;margin-left:6px;background:var(--navy);color:#fff;border-radius:50%;width:16px;height:16px;text-align:center;line-height:16px;font-size:10px;cursor:help;font-weight:700;" title="Standard : PPE de faible notoriété, risque maîtrisé, vigilance normale suffisante.&#10;Vigilance renforcée (EDD) : PPE à risque élevé (fonctions exposées, pays sensible) — mesures additionnelles obligatoires, validation direction requise.&#10;Refus : risque inacceptable ou impossibilité d'identifier/vérifier le client — conservez le dossier 5 ans.">?</span>
  </label>
  <select id="ppeDec">
    <option>Standard</option>
    <option>Vigilance renforcée (EDD)</option>
    <option>Refus</option>
  </select>
  <div id="ppeDecHelp" style="display:none;margin-top:6px;font-size:11px;border-radius:6px;padding:8px 10px;line-height:1.5;"></div>
</div>
          <div class="field"><label>Utilisation d'espèces prévue ?</label><select id="especes"><option>Non</option><option>Oui</option></select></div>
          <div class="field"><label>Montant max. espèces (XOF)</label><input type="text" id="especesMt" class="mono"></div>
        </div>
      </div>
    </div>
    <div class="card">
      <div class="card-head"><h3>📊 Indicateurs LBC &amp; Niveau de Risque Global</h3></div>
      <div class="card-body">
        <div class="grid2">
          <div class="field"><label>Fréquence des opérations</label><select id="rFreq"><option>Occasionnelle</option><option>Régulière</option><option>Récurrente / Groupe structuré</option></select></div>
          <div class="field"><label>Pays impliqués</label><input type="text" id="rPays"></div>
        </div>
        <div class="sep"><div class="sep-line"></div><div class="sep-label">Indicateurs de risque LBC/FT</div><div class="sep-line"></div></div>
        <div class="cbox-grid">
          <label class="cbox-item"><input type="checkbox" id="i1"> Domiciliation d'entreprises sans activité réelle</label>
          <label class="cbox-item"><input type="checkbox" id="i2"> Création de sociétés multiples / éphémères</label>
          <label class="cbox-item"><input type="checkbox" id="i3"> Comptes bancaires multi-pays sans justification</label>
          <label class="cbox-item"><input type="checkbox" id="i4"> Utilisation de sociétés écrans / offshore</label>
          <label class="cbox-item"><input type="checkbox" id="i5"> Restructurations fréquentes ou atypiques</label>
          <label class="cbox-item"><input type="checkbox" id="i6"> Transactions transfrontalières sans rationalité économique</label>
        </div>
        <div class="sep"><div class="sep-line"></div><div class="sep-label">Niveau de risque global</div><div class="sep-line"></div></div>
        <div class="risk-bar">
          <button class="risk-btn risk-f on" id="rb-f" onclick="setRisk('Faible')">✅ Faible</button>
          <button class="risk-btn risk-m" id="rb-m" onclick="setRisk('Moyen')">⚠️ Moyen</button>
          <button class="risk-btn risk-e" id="rb-e" onclick="setRisk('Élevé')">🚨 Élevé</button>
        </div>
      </div>
    </div>
    <div class="trow-actions">
      <button class="btn btn-out" onclick="resetKYC()">🗑 Réinitialiser</button>
      <button class="btn btn-gold" onclick="validerKYC()">✅ Valider le KYC</button>
    </div>
  </div>

  <!-- ══════════ ACTIVITÉ & CARTOGRAPHIE ══════════ -->
  <div class="panel" id="panel-activite">
    <div class="card">
      <div class="card-head"><h3>🏭 Description de l'Activité du Client</h3><span class="badge">GAFI Rec. 10 — ABR</span></div>
      <div class="card-sub">Caractérisation précise de l'activité — Base de la cartographie des risques</div>
      <div class="card-body">
        <div class="alert alert-info mb0"><span class="alert-icon">ℹ️</span><div>Ces informations constituent le socle documentaire de votre Approche Basée sur les Risques. Elles doivent être suffisamment précises pour justifier votre évaluation devant la CENTIF ou un contrôleur professionnel.</div></div>
      </div>
    </div>

    <div class="card">
      <div class="card-head"><h3>🔎 Nature &amp; Description de l'Activité</h3></div>
      <div class="card-body">
        <div class="grid2">
          <div class="field"><label>Secteur d'activité principal</label>
            <select id="actSecteur" onchange="detectSecteur()">
              <option value="">— Sélectionner —</option>
              <option>Agriculture / Agroalimentaire</option>
              <option>Négoce de matières premières</option>
              <option>Négoce de métaux précieux / pierres</option>
              <option>Immobilier / Promotion immobilière</option>
              <option>Construction / BTP</option>
              <option>Commerce général / Distribution</option>
              <option>Import-Export</option>
              <option>Transport / Logistique</option>
              <option>Industrie manufacturière</option>
              <option>Énergie / Pétrole / Mines</option>
              <option>Services financiers / Fintech</option>
              <option>Transfert de fonds / Change manuel (MVTS)</option>
              <option>Jeux / Casinos / Paris</option>
              <option>Hôtellerie / Restauration / Tourisme</option>
              <option>Professions juridiques / Notariat</option>
              <option>Santé / Pharmacie</option>
              <option>Technologies / Informatique</option>
              <option>ONG / Association / Fondation</option>
              <option>Holding / Participation</option>
              <option>Autre</option>
            </select>
          </div>
          <div class="field"><label>Sous-secteur / Précision</label><input type="text" id="actSousSecteur" placeholder="Ex: négoce de cacao, filiale holding régionale…"></div>
          <div class="field full"><label>Description précise de l'activité</label><textarea id="actDescription" rows="3" placeholder="Décrire en détail la nature des opérations : que vend / achète / produit le client ? Comment génère-t-il ses revenus ?"></textarea></div>
          <div class="field full"><label>Clientèle du client (qui sont ses propres clients ?)</label><textarea id="actClientele" rows="2" placeholder="Ex: PME locales, particuliers, clients institutionnels, clientèle internationale…"></textarea></div>
          <div class="field"><label>Zone géographique d'opération principale</label>
            <select id="actZoneGeo">
              <option>Locale (Côte d'Ivoire uniquement)</option>
              <option>Régionale (UEMOA / CEDEAO)</option>
              <option>Continentale (Afrique)</option>
              <option>Internationale (Europe / Asie / Amériques)</option>
              <option>Multi-zones dont pays à risque élevé</option>
            </select>
          </div>
          <div class="field"><label>Ancienneté de l'activité</label>
            <select id="actAnciennete">
              <option>Moins de 1 an (création récente)</option>
              <option>1 à 3 ans</option>
              <option>3 à 10 ans</option>
              <option>Plus de 10 ans</option>
            </select>
          </div>
          <div class="field"><label>Chiffre d'affaires annuel (ordre de grandeur)</label>
            <select id="actCA">
              <option>Inférieur à 50 millions XOF</option>
              <option>50 M à 500 M XOF</option>
              <option>500 M à 2 Mds XOF</option>
              <option>Supérieur à 2 Mds XOF</option>
              <option>Non communiqué</option>
            </select>
          </div>
          <div class="field"><label>Effectifs salariés</label>
            <select id="actEffectif">
              <option>0 – 5 (micro-entreprise)</option>
              <option>6 – 50 (TPE)</option>
              <option>51 – 250 (PME)</option>
              <option>Plus de 250 (grande entreprise)</option>
            </select>
          </div>
        </div>
        <div class="sep"><div class="sep-line"></div><div class="sep-label">Flux financiers &amp; opérationnels</div><div class="sep-line"></div></div>
        <div class="grid2">
          <div class="field"><label>Part des règlements en espèces</label>
            <select id="actEspeces" onchange="cartoAutoUpdate()">
              <option value="L">Nulle ou marginale (inférieure à 10 %)</option>
              <option value="M">Modérée (10 % – 30 %)</option>
              <option value="H">Importante (supérieure à 30 %)</option>
            </select>
          </div>
          <div class="field"><label>Transactions internationales</label>
            <select id="actTransIntl" onchange="cartoAutoUpdate()">
              <option value="L">Aucune</option>
              <option value="M">Occasionnelles</option>
              <option value="H">Régulières / constitutives de l'activité</option>
            </select>
          </div>
          <div class="field"><label>Recours à des intermédiaires ou tiers payeurs</label>
            <select id="actIntermediaires" onchange="cartoAutoUpdate()">
              <option value="L">Non</option>
              <option value="M">Oui, identifiés et justifiés</option>
              <option value="H">Oui, dont la structure est opaque</option>
            </select>
          </div>
          <div class="field"><label>Complexité de la structure juridique</label>
            <select id="actStructure" onchange="cartoAutoUpdate()">
              <option value="L">Simple (entité unique)</option>
              <option value="M">Groupe avec filiales connues</option>
              <option value="H">Groupe complexe, chaînes de participations, offshore</option>
            </select>
          </div>
          <div class="field full"><label>Principaux fournisseurs ou partenaires commerciaux</label><textarea id="actFournisseurs" rows="2" placeholder="Ex: fournisseurs étrangers, partenaires financiers, distributeurs régionaux…"></textarea></div>
          <div class="field full"><label>Observations particulières sur l'activité</label><textarea id="actObservations" rows="2" placeholder="Toute information pertinente non couverte ci-dessus…"></textarea></div>
        </div>
      </div>
    </div>

    <div class="card">
      <div class="card-head"><h3>⚠️ Secteurs à Risque Élevé — GAFI / CENTIF</h3></div>
      <div class="card-sub">Cliquez sur le(s) secteur(s) correspondant à l'activité du client — Alertes automatiques</div>
      <div class="card-body">
        <div class="alert alert-warn"><span class="alert-icon">⚠️</span><div>Les secteurs ci-dessous sont identifiés par le GAFI et la CENTIF comme vecteurs privilégiés de blanchiment. Leur sélection déclenche automatiquement un niveau de risque élevé sur l'axe "Activité" de la cartographie.</div></div>
        <div class="sector-grid" id="sectorGrid"></div>
      </div>
    </div>

    <!-- CARTOGRAPHIE -->
    <div class="card">
      <div class="card-head"><h3>🗺️ Cartographie des Risques — Notation par Axe</h3><span class="badge">ABR — GAFI Rec. 1</span></div>
      <div class="card-sub">5 axes d'évaluation — Notation individuelle Faible / Moyen / Élevé</div>
      <div class="card-body">
        <div class="alert alert-info"><span class="alert-icon">ℹ️</span><div>Notez chaque axe en fonction des informations collectées. Les seuils sont automatiquement calculés. Vous pouvez surclasser manuellement la décision finale avec obligation de justification (règle GAFI).</div></div>
        <div class="rf-grid" id="rfGrid"></div>
      </div>
    </div>

    <!-- MATRICE + SCORE -->
    <div class="card">
      <div class="card-head"><h3>📐 Matrice Probabilité × Impact &amp; Score Composite</h3></div>
      <div class="card-body">
        <div class="score-display">
          <div class="score-num"><span id="scoreVal">—</span><span class="score-max">/100</span></div>
          <div id="scoreLbl" class="score-lbl">Complétez la notation des 5 axes</div>
          <div class="score-bar-wrap"><div class="score-bar" id="scoreBar" style="width:0%"></div></div>
          <div style="font-size:11px;opacity:.6;margin-top:8px">Score pondéré : Activité 30% · Client 20% · Géographie 20% · Canal 15% · Produit 15%</div>
        </div>
        <div class="matrix-wrap">
          <div class="matrix" id="matrix"></div>
        </div>
        <div class="justif-zone">
          <h4>⚖️ Décision finale de l'associé &amp; justification</h4>
          <div class="grid2">
            <div class="field"><label>Niveau de risque retenu (ABR)</label>
              <div class="risk-bar"><button class="risk-btn risk-f on" id="carto-rb-f" onclick="setCartoRisk('Faible')">✅ Faible</button><button class="risk-btn risk-m" id="carto-rb-m" onclick="setCartoRisk('Moyen')">⚠️ Moyen</button><button class="risk-btn risk-e" id="carto-rb-e" onclick="setCartoRisk('Élevé')">🚨 Élevé</button></div>
            </div>
            <div class="field"><label>Surclassement par l'associé</label>
              <select id="cartoSurclass"><option value="non">Non — je valide le score automatique</option><option value="hausse">Oui — j'élève le risque (préciser ci-dessous)</option><option value="baisse">Oui — j'abaisse le risque (préciser ci-dessous)</option></select>
            </div>
            <div class="field full"><label>Justification de la décision / mesures d'atténuation</label>
              <textarea id="cartoJustif" rows="3" placeholder="Ex: Malgré un score moyen, la présence d'une PPE parmi les BE justifie un classement élevé. Mesures renforcées : EDD, visites sur site, suivi trimestriel…"></textarea>
            </div>
            <div class="field"><label>Mesures de vigilance décidées</label>
              <select id="cartoVigilance"><option>Standard (VS)</option><option>Simplifiée (VSI) — sous conditions</option><option>Renforcée (VR) — EDD obligatoire</option></select>
            </div>
            <div class="field"><label>Périodicité de révision du dossier</label>
              <select id="cartoPeriode"><option>Annuelle</option><option>Semestrielle</option><option>Trimestrielle</option><option>Continue</option></select>
            </div>
          </div>
        </div>
      </div>
    </div>

    <div class="trow-actions">
      <button class="btn btn-out" onclick="resetCarto()">🗑 Réinitialiser</button>
      <button class="btn btn-gold" onclick="validerCarto()">✅ Valider la Cartographie</button>
    </div>
  </div>

  <!-- ══════════ QUESTIONNAIRE ══════════ -->
  <div class="panel" id="panel-questionnaire">
    <div class="card">
      <div class="card-head"><h3>📋 Questionnaire d'Acceptation de Client &amp; de Mission</h3><span class="badge">Cabinet 2AàZ</span></div>
      <div class="card-body">
        <div class="grid2">
          <div class="field"><label>Nouveau client ?</label><select id="qNew"><option>Oui – nouveau client</option><option>Non – client existant</option></select></div>
          <div class="field"><label>Type de mission</label>
            <select id="qType" onchange="switchMission(this.value)">
              <option value="CAC">Commissariat aux comptes</option>
              <option value="EC">Expertise comptable</option>
              <option value="CONSEIL">Conseil</option>
              <option value="FORMATION">Formation</option>
            </select>
          </div>
        </div>
      </div>
    </div>
    <div class="card">
      <div class="card-body" style="padding-bottom:0">
        <div class="mtabs">
          <div class="mtab active" data-qt="prospect" onclick="qTab('prospect')">1 · Prospect</div>
          <div class="mtab" data-qt="mission" onclick="qTab('mission')">2 · Mission</div>
          <div class="mtab" data-qt="precedent" onclick="qTab('precedent')">3 · Auditeur précédent</div>
          <div class="mtab" data-qt="eval" onclick="qTab('eval')">4 · Évaluation Associé</div>
          <div class="mtab" data-qt="honoraires" onclick="qTab('honoraires')">5 · Honoraires</div>
          <div class="mtab" data-qt="signoff" onclick="qTab('signoff')">6 · Sign off</div>
          <div class="mtab" data-qt="conclusion" onclick="qTab('conclusion')">7 · Conclusion</div>
          <div class="mtab" data-qt="bepep" onclick="qTab('bepep')">8 · BE &amp; PEP</div>
        </div>
      </div>
      <!-- Tab Prospect -->
      <div class="card-body mpanel active" id="qt-prospect">
        <div class="grid2">
          <div class="field"><label>Nom / Raison sociale</label><input type="text" id="qNom"></div>
          <div class="field"><label>Adresse géographique</label><input type="text" id="qAdresse"></div>
          <div class="field"><label>Secteur d'activités</label><input type="text" id="qSecteur"></div>
          <div class="field"><label>Téléphone</label><input type="tel" id="qTel"></div>
          <div class="field"><label>Email</label><input type="email" id="qEmail"></div>
          <div class="field"><label>RCCM</label><input type="text" id="qRCCM" class="mono"></div>
          <div class="field"><label>DG – Nom</label><input type="text" id="qDGn"></div>
          <div class="field"><label>DAF – Nom</label><input type="text" id="qDAFn"></div>
          <div class="field"><label>PCA – Nom</label><input type="text" id="qPCAn"></div>
          <div class="field"><label>Actionnaire principal 1</label><input type="text" id="qAct1"></div>
        </div>
      </div>
      <!-- Tab Mission -->
      <div class="card-body mpanel" id="qt-mission">
        <div class="grid1">
          <div class="field"><label>Description de la mission</label><textarea id="qDesc" rows="3"></textarea></div>
          <div class="field"><label>Objectifs de la mission</label><textarea id="qObj" rows="2"></textarea></div>
        </div>
        <div class="grid2">
          <div class="field"><label>Durée estimée</label><input type="text" id="qDuree"></div>
          <div class="field"><label>Budget estimé (XOF)</label><input type="text" id="qBudget" class="mono"></div>
          <div class="field"><label>Déplacements requis ?</label><div class="rgroup" id="rg-dep"></div></div>
          <div class="field"><label>Compétences requises disponibles ?</label><div class="rgroup" id="rg-comp"></div></div>
          <div class="field"><label>Indépendance OK ?</label><div class="rgroup" id="rg-ind"></div></div>
          <div class="field"><label>Conflits d'intérêts ?</label><div class="rgroup" id="rg-conf"></div></div>
          <div class="field full"><label>Mesures de sauvegarde</label><textarea id="qSauv" rows="2"></textarea></div>
        </div>
        <div id="missionSpec"></div>
      </div>
      <!-- Tab Précédent -->
      <div class="card-body mpanel" id="qt-precedent">
        <div class="grid2">
          <div class="field"><label>Auditeur précédent ?</label><div class="rgroup" id="rg-prec"></div></div>
          <div class="field"><label>Nom du professionnel précédent</label><input type="text" id="qPrecNom"></div>
          <div class="field"><label>Durée de sa relation</label><input type="text" id="qPrecDur"></div>
          <div class="field"><label>Raisons du changement</label><textarea id="qPrecRais" rows="2"></textarea></div>
          <div class="field"><label>Autorisation de communication ?</label><div class="rgroup" id="rg-auth"></div></div>
          <div class="field"><label>Contact établi ?</label><div class="rgroup" id="rg-cont"></div></div>
        </div>
      </div>
      <!-- Tab Eval -->
      <div class="card-body mpanel" id="qt-eval">
        <div class="grid1">
          <div class="field"><label>Procédures supplémentaires requises ?</label><div class="rgroup" id="rg-proc"></div></div>
          <div class="field"><label>Résumé des procédures</label><textarea id="qProcDet" rows="3"></textarea></div>
          <div class="field"><label>Problèmes identifiés ?</label><div class="rgroup" id="rg-prob"></div></div>
          <div class="field"><label>Détail des problèmes</label><textarea id="qProbDet" rows="2"></textarea></div>
        </div>
      </div>
      <!-- Tab Honoraires -->
      <div class="card-body mpanel" id="qt-honoraires">
        <div class="grid2">
          <div class="field"><label>Taux de récupération anticipé (%)</label><input type="text" id="qTaux" class="mono"></div>
          <div class="field"><label>Taux acceptable ?</label><div class="rgroup" id="rg-taux"></div></div>
          <div class="field"><label>Montant honoraires (XOF HT)</label><input type="text" id="qHonor" class="mono"></div>
          <div class="field"><label>Modalité de paiement</label><select id="qModPmt"><option>Virement bancaire</option><option>Chèque</option><option>Espèces (dans la limite légale)</option><option>Mobile Money</option></select></div>
          <div class="field full"><label>Échéancier</label><textarea id="qEcheancier" rows="2"></textarea></div>
        </div>
      </div>
      <!-- Tab Signoff -->
      <div class="card-body mpanel" id="qt-signoff">
        <div class="alert alert-warn"><span class="alert-icon">⚠️</span><div>Le soussigné certifie avoir rempli le formulaire d'acceptation et que toutes les informations sont exactes et complètes.</div></div>
        <div class="grid3">
          <div class="field"><label>Nom du responsable</label><input type="text" id="qSignNom"></div>
          <div class="field"><label>Grade / Fonction</label><input type="text" id="qSignGrade"></div>
          <div class="field"><label>Date de sign off</label><input type="date" id="qSignDate"></div>
          <div class="field"><label>Associé signataire</label><input type="text" id="qAssocNom"></div>
          <div class="field"><label>Date de validation</label><input type="date" id="qAssocDate"></div>
        </div>
      </div>
      <!-- Tab Conclusion -->
      <div class="card-body mpanel" id="qt-conclusion">
        <div class="grid2">
          <div class="field"><label>Risque évalué</label><select id="qRisqEval"><option>Faible</option><option>Moyen</option><option>Élevé</option></select></div>
          <div class="field"><label>Décision finale</label><select id="qDecision"><option>Acceptée – Standard</option><option>Acceptée – avec conditions</option><option>Acceptée – Vigilance renforcée</option><option>Refusée</option></select></div>
          <div class="field full"><label>Motif / conditions</label><textarea id="qDecMotif" rows="3"></textarea></div>
          <div class="field"><label>Nom Président 2AàZ</label><input type="text" id="qPresNom"></div>
          <div class="field"><label>Date de la décision</label><input type="date" id="qPresDate"></div>
        </div>
      </div>
      <!-- Tab BE PEP -->
      <div class="card-body mpanel" id="qt-bepep">
        <div style="overflow-x:auto">
          <table class="dtable" id="beTable">
            <thead><tr><th>Nom complet</th><th>Date naissance</th><th>Nationalité</th><th>Adresse</th><th>% participation</th><th></th></tr></thead>
            <tbody id="beTbody"><tr><td colspan="6" style="text-align:center;padding:14px;color:var(--g3)">Aucun BE renseigné</td></tr></tbody>
          </table>
        </div>
        <button class="btn btn-out btn-sm mt8" onclick="addBErow()">＋ Ajouter une ligne BE</button>
        <div class="sep"><div class="sep-line"></div><div class="sep-label">PEP</div><div class="sep-line"></div></div>
        <div class="field" style="margin-bottom:10px"><label>PEP identifiés ?</label><div class="rgroup" id="rg-pep"></div></div>
        <div style="overflow-x:auto">
          <table class="dtable" id="pepTable">
            <thead><tr><th>Nom PEP</th><th>Fonction</th><th>Lien avec prospect</th><th>Pays</th><th>Début fonction</th><th></th></tr></thead>
            <tbody id="pepTbody"><tr><td colspan="6" style="text-align:center;padding:14px;color:var(--g3)">Aucun PEP renseigné</td></tr></tbody>
          </table>
        </div>
        <button class="btn btn-out btn-sm mt8" onclick="addPEProw()">＋ Ajouter un PEP</button>
      </div>
    </div>
    <div class="trow-actions">
      <button class="btn btn-out" onclick="resetQuest()">🗑 Réinitialiser</button>
      <button class="btn btn-gold" onclick="validerQuest()">✅ Valider le Questionnaire</button>
      <button class="btn btn-navy" onclick="genererLettreAcceptation()" id="btnLettre" style="display:none">
        📄 Générer la lettre d'acceptation
      </button>
    </div>
  </div>


  <!-- ══════════ ÉTHIQUE OHADA ══════════ -->
  <div class="panel" id="panel-ethique">

    <!-- INTRO CONTEXTUELLE -->
    <div class="card">
      <div class="card-head"><h3>⚖️ Indépendance &amp; Éthique OHADA — Services Non-Audit</h3></div>
      <div class="card-body">
        <div class="alert alert-info" style="margin-bottom:14px">
          <span class="alert-icon">ℹ️</span>
          <div><strong>À qui s'applique cet onglet ?</strong> Uniquement aux Commissaires aux Comptes (CAC) qui envisagent de réaliser un service non-audit (comptabilité, fiscalité, conseil…) pour un client dont ils assurent déjà l'audit légal. Pour les missions d'expertise comptable classiques (sans mandat CAC), cet onglet n'est pas obligatoire.</div>
        </div>
        <div style="background:var(--g1);border-radius:9px;padding:14px 16px;margin-bottom:14px">
          <label style="font-size:13px;font-weight:700;color:var(--navy);display:flex;align-items:center;gap:10px;cursor:pointer">
            <input type="checkbox" id="ethIsCac" onchange="toggleEthiqueMode()" style="width:18px;height:18px;cursor:pointer">
            Cette mission implique un mandat de Commissaire aux Comptes (CAC) sur ce client
          </label>
          <div id="ethCacHelp" style="font-size:12px;color:var(--g4);margin-top:6px;margin-left:28px">
            Cochez cette case si votre cabinet détient un mandat CAC sur ce client ET envisage un service non-audit simultanément.
          </div>
        </div>
        <div id="ethCacWarning" style="display:none">
          <div class="alert alert-warn mb0">
            <span class="alert-icon">⚠️</span>
            <div><strong>Règle d'or OHADA :</strong> L'objectif est de servir le client sans jamais compromettre la mission d'assurance. Un cabinet ne peut exercer aucune responsabilité de direction pour un client d'audit. Complétez l'analyse ci-dessous.</div>
          </div>
        </div>
        <div id="ethNotCacNotice" style="display:none">
          <div class="alert" style="background:var(--greenp);border:1.5px solid var(--green)">
            <span class="alert-icon">✅</span>
            <div><strong>Pas de contrainte d'indépendance CAC.</strong> Votre mission est une prestation d'expertise comptable classique — les règles d'indépendance CAC ne s'appliquent pas. Vous pouvez ignorer cet onglet et passer à la vérification des sanctions.</div>
          </div>
        </div>
      </div>
    </div>

    <!-- IDENTIFICATION DU CLIENT ET SERVICE -->
    <div class="card">
      <div class="card-head"><h3>📋 Identification — Client &amp; Service envisagé</h3></div>
      <div class="card-body">
        <div class="grid2">
          <div class="field">
            <label>Client concerné (depuis KYC)</label>
            <input type="text" id="ethClient" placeholder="Nom du client / entité" style="font-weight:600">
          </div>
          <div class="field">
            <label>Statut EIP du client</label>
            <div class="eip-toggle" style="margin-top:6px">
              <button class="eip-btn" id="eipBtnOui" onclick="setEIP(true)">🏛️ EIP<br><span style="font-size:10px;font-weight:400">Entité d'Intérêt Public<br>(banque, assurance, coté…)</span></button>
              <button class="eip-btn" id="eipBtnNon" onclick="setEIP(false)">🏢 Non-EIP<br><span style="font-size:10px;font-weight:400">Entreprise ordinaire<br>non soumise à règles EIP</span></button>
            </div>
          </div>
        </div>
        <div class="field" style="margin-top:4px">
          <label>Nature du service non-audit envisagé</label>
          <input type="text" id="ethService" placeholder="Ex : Assistance fiscale, conseil en organisation, préparation des déclarations IS…" oninput="resetDecisionTree()">
        </div>
        <div class="grid2">
          <div class="field">
            <label>Montant estimé des honoraires (XOF)</label>
            <input type="text" id="ethHonoraires" class="mono" placeholder="Ex : 2 500 000">
          </div>
          <div class="field">
            <label>Collaborateur en charge</label>
            <input type="text" id="ethCollab" placeholder="Nom de l'associé / collaborateur">
          </div>
        </div>
      </div>
    </div>

    <!-- ARBRE DE DÉCISION INTERACTIF -->
    <div class="card">
      <div class="card-head"><h3>🌳 Arbre de Décision — Compatibilité du service</h3></div>
      <div class="card-body">

        <!-- BREADCRUMB -->
        <div class="dt-path" id="dtPath">
          <span class="dt-crumb active">Étape 1 : Responsabilité de direction</span>
        </div>

        <!-- VERDICT ZONE (masqué au départ) -->
        <div id="dtVerdict" style="display:none"></div>

        <!-- ÉTAPE 1 : Responsabilité de direction -->
        <div class="dt-wrap" id="dtStep1">
          <div class="dt-question">
            Le service envisagé implique-t-il une <strong>responsabilité de direction</strong> pour ce client ?
            <span class="dt-ref">Responsabilité de direction = prendre des décisions managériales, exercer un rôle de DG, DAF, Directeur général, General Counsel, ou toute fonction de pilotage opérationnel au sein du client. — Réf. Code OHADA, Règle d'or §1</span>
          </div>
          <div class="dt-choices">
            <button class="dt-btn oui" onclick="dtAnswer(1,'oui')">⛔ OUI — Le service implique une prise de décision au nom du client</button>
            <button class="dt-btn non" onclick="dtAnswer(1,'non')">✅ NON — Le cabinet reste en position de conseil / exécution technique</button>
          </div>
        </div>

        <!-- ÉTAPE 2 : Calcul fiscal pour écriture comptable -->
        <div class="dt-wrap" id="dtStep2" style="display:none">
          <div class="dt-question">
            Le service envisagé est-il un <strong>calcul fiscal destiné à alimenter une écriture comptable significative</strong> (ex : impôt courant, impôt différé, provisions fiscales pour les états financiers) ?
            <span class="dt-ref">Distinctif EIP/Non-EIP. Pour un client EIP, ce type de calcul servant d'écritures aux états financiers est INTERDIT car il crée une menace d'auto-révision. Pour Non-EIP, autorisé avec sauvegardes. — Réf. Matrice services fiscaux §6</span>
          </div>
          <div class="dt-choices">
            <button class="dt-btn oui" onclick="dtAnswer(2,'oui')">📊 OUI — Calcul fiscal pour écritures comptables des états financiers</button>
            <button class="dt-btn non" onclick="dtAnswer(2,'non')">📋 NON — Autre type de service fiscal ou non-fiscal</button>
          </div>
        </div>

        <!-- ÉTAPE 3 : Représentation en justice -->
        <div class="dt-wrap" id="dtStep3" style="display:none">
          <div class="dt-question">
            Le service envisagé implique-t-il une <strong>représentation formelle du client devant un tribunal ou une juridiction</strong> (contentieux fiscal, litige commercial, arbitrage) avec des montants significatifs ?
            <span class="dt-ref">Le rôle de Représentant (avocat/défenseur) est interdit si les montants sont significatifs. Le conseil permanent (support technique) reste autorisé. — Réf. Assistance contentieux fiscaux §8 &amp; Gestion litiges §10</span>
          </div>
          <div class="dt-choices">
            <button class="dt-btn oui" onclick="dtAnswer(3,'oui')">⚖️ OUI — Représentation formelle devant une juridiction (montants significatifs)</button>
            <button class="dt-btn non" onclick="dtAnswer(3,'non')">💡 NON — Conseil technique / support / assistance non représentative</button>
          </div>
        </div>

        <!-- ÉTAPE 4 : Type de service résiduel -->
        <div class="dt-wrap" id="dtStep4" style="display:none">
          <div class="dt-question">
            Le service envisagé est-il l'un des suivants ? (sélectionnez la catégorie la plus proche)
            <span class="dt-ref">Pour tous ces services, une analyse des menaces est obligatoire avant d'accepter. — Réf. Arbre de décision §11</span>
          </div>
          <div class="svc-matrix" style="margin-top:12px">
            <div class="svc-card" onclick="selectSvcType('fiscal_decl',this)">
              <h4>📝 Préparation de déclarations fiscales</h4>
              <p style="font-size:11px;color:var(--g4);margin-bottom:6px">IS, TVA, déclarations annuelles…</p>
              <span class="svc-pill pill-cond">AUTORISÉ SOUS CONDITION</span>
            </div>
            <div class="svc-card" onclick="selectSvcType('fiscal_conseil',this)">
              <h4>💡 Conseil &amp; Planification fiscale</h4>
              <p style="font-size:11px;color:var(--g4);margin-bottom:6px">Optimisation fiscale, restructuration…</p>
              <span class="svc-pill pill-cas">ANALYSE CAS PAR CAS</span>
            </div>
            <div class="svc-card" onclick="selectSvcType('transactionnel',this)">
              <h4>🤝 Services transactionnels</h4>
              <p style="font-size:11px;color:var(--g4);margin-bottom:6px">Due diligence, assistance cession, fusion…</p>
              <span class="svc-pill pill-cond">AUTORISÉ SOUS CONDITIONS</span>
            </div>
            <div class="svc-card" onclick="selectSvcType('juridique_conseil',this)">
              <h4>⚖️ Conseil juridique (non représentation)</h4>
              <p style="font-size:11px;color:var(--g4);margin-bottom:6px">Rédaction contrats, avis juridique…</p>
              <span class="svc-pill pill-cas">ANALYSE CAS PAR CAS</span>
            </div>
            <div class="svc-card" onclick="selectSvcType('organisation',this)">
              <h4>🏗️ Conseil en organisation / SI</h4>
              <p style="font-size:11px;color:var(--g4);margin-bottom:6px">Réorganisation, système d'information…</p>
              <span class="svc-pill pill-cas">ANALYSE CAS PAR CAS</span>
            </div>
            <div class="svc-card" onclick="selectSvcType('autre',this)">
              <h4>📋 Autre service</h4>
              <p style="font-size:11px;color:var(--g4);margin-bottom:6px">Non listé ci-dessus</p>
              <span class="svc-pill pill-cas">ÉVALUATION REQUISE</span>
            </div>
          </div>
          <div class="dt-choices" style="margin-top:8px">
            <button class="dt-btn non" id="dtStep4Next" onclick="dtAnswer(4,'autre')" style="display:none">→ Analyser les menaces pour ce service</button>
          </div>
        </div>

      </div>
    </div>

    <!-- ANALYSE DES MENACES (conditionnelle) -->
    <div class="card" id="menacesCard" style="display:none">
      <div class="card-head"><h3>🔬 Analyse des Menaces — Pare-feu &amp; Sauvegardes</h3></div>
      <div class="card-body">
        <div class="alert alert-warn" style="margin-bottom:14px">
          <span class="alert-icon">⚠️</span>
          <div>Pour ce type de service, les deux menaces principales à évaluer sont : <strong>la menace d'auto-révision</strong> (risque d'avoir à réévaluer son propre travail lors de l'audit) et <strong>la menace d'intérêt personnel</strong> (risque que les honoraires influencent le jugement d'audit).</div>
        </div>

        <h4 style="font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:1px;color:var(--g4);margin-bottom:10px">🛡️ Vérification des sauvegardes obligatoires</h4>

        <div class="checklist-item" id="cl1" onclick="toggleCL(1)">
          <span class="cl-ico" id="cl1-ico">⬜</span>
          <div class="cl-body">
            <div class="cl-label">La direction du client a désigné un responsable compétent qui supervise et prend les décisions finales</div>
            <div class="cl-sub">Le client ne délègue pas sa responsabilité au cabinet — Réf. Règle d'or §3 (Rôle obligatoire de la direction)</div>
            <div class="cl-toggle">
              <button class="cl-t-btn oui" id="cl1-oui" onclick="event.stopPropagation();setCL(1,'oui')">✓ Oui</button>
              <button class="cl-t-btn non" id="cl1-non" onclick="event.stopPropagation();setCL(1,'non')">✗ Non</button>
            </div>
          </div>
        </div>

        <div class="checklist-item" id="cl2" onclick="toggleCL(2)">
          <span class="cl-ico" id="cl2-ico">⬜</span>
          <div class="cl-body">
            <div class="cl-label">Le cabinet a refusé toute prise de décision managériale pour ce service</div>
            <div class="cl-sub">Les recommandations sont soumises à l'approbation du client, le cabinet ne décide pas à sa place</div>
            <div class="cl-toggle">
              <button class="cl-t-btn oui" id="cl2-oui" onclick="event.stopPropagation();setCL(2,'oui')">✓ Oui</button>
              <button class="cl-t-btn non" id="cl2-non" onclick="event.stopPropagation();setCL(2,'non')">✗ Non</button>
            </div>
          </div>
        </div>

        <div class="checklist-item" id="cl3" onclick="toggleCL(3)">
          <span class="cl-ico" id="cl3-ico">⬜</span>
          <div class="cl-body">
            <div class="cl-label">Les honoraires du service non-audit sont fixes et ne dépendent PAS d'un résultat soumis à un jugement d'audit</div>
            <div class="cl-sub">Honoraires subordonnés interdits si le montant est significatif — Réf. Pare-feu financier §4</div>
            <div class="cl-toggle">
              <button class="cl-t-btn oui" id="cl3-oui" onclick="event.stopPropagation();setCL(3,'oui')">✓ Oui</button>
              <button class="cl-t-btn non" id="cl3-non" onclick="event.stopPropagation();setCL(3,'non')">✗ Non</button>
            </div>
          </div>
        </div>

        <div class="checklist-item" id="cl4" onclick="toggleCL(4)">
          <span class="cl-ico" id="cl4-ico">⬜</span>
          <div class="cl-body">
            <div class="cl-label">Les menaces d'auto-révision ont été identifiées et documentées dans le dossier</div>
            <div class="cl-sub">Documentation obligatoire : nature de la menace, niveau d'intensité, mesures correctives envisagées</div>
            <div class="cl-toggle">
              <button class="cl-t-btn oui" id="cl4-oui" onclick="event.stopPropagation();setCL(4,'oui')">✓ Oui</button>
              <button class="cl-t-btn non" id="cl4-non" onclick="event.stopPropagation();setCL(4,'non')">✗ Non</button>
            </div>
          </div>
        </div>

        <div class="checklist-item" id="cl5" onclick="toggleCL(5)">
          <span class="cl-ico" id="cl5-ico">⬜</span>
          <div class="cl-body">
            <div class="cl-label">Des mesures de sauvegarde actives et efficaces sont en place (équipe séparée, revue indépendante, Chinese wall…)</div>
            <div class="cl-sub">La sauvegarde doit être proportionnée à l'intensité de la menace identifiée</div>
            <div class="cl-toggle">
              <button class="cl-t-btn oui" id="cl5-oui" onclick="event.stopPropagation();setCL(5,'oui')">✓ Oui</button>
              <button class="cl-t-btn non" id="cl5-non" onclick="event.stopPropagation();setCL(5,'non')">✗ Non</button>
            </div>
          </div>
        </div>

        <div class="checklist-item" id="cl6" onclick="toggleCL(6)">
          <span class="cl-ico" id="cl6-ico">⬜</span>
          <div class="cl-body">
            <div class="cl-label">L'associé principal d'audit n'est PAS évalué ou rémunéré sur sa capacité à vendre ce service non-audit au client</div>
            <div class="cl-sub">Interdiction de lier la rémunération des associés d'audit aux ventes de services non-audit — Réf. Pare-feu financier §4</div>
            <div class="cl-toggle">
              <button class="cl-t-btn oui" id="cl6-oui" onclick="event.stopPropagation();setCL(6,'oui')">✓ Oui</button>
              <button class="cl-t-btn non" id="cl6-non" onclick="event.stopPropagation();setCL(6,'non')">✗ Non</button>
            </div>
          </div>
        </div>

        <div class="field" style="margin-top:14px">
          <label>Description des sauvegardes mises en place</label>
          <textarea id="ethSauvegardes" rows="3" placeholder="Ex : Équipe dédiée distincte de l'équipe d'audit, revue par associé non impliqué dans l'audit, accord formel du client sur sa responsabilité de validation des livrables…" oninput="evalEthique()"></textarea>
        </div>
        <div class="field">
          <label>Justification du niveau de menace retenu</label>
          <textarea id="ethJustif" rows="2" placeholder="Ex : Menace d'auto-révision FAIBLE car les calculs sont routiniers et non significatifs par rapport aux états financiers pris dans leur ensemble…" oninput="evalEthique()"></textarea>
        </div>
      </div>
    </div>

    <!-- VERDICT FINAL -->
    <div class="card" id="ethVerdictCard" style="display:none">
      <div class="card-head"><h3>🏛️ Verdict Final — Compatibilité du Service</h3></div>
      <div class="card-body" id="ethVerdictBody"></div>
    </div>

    <!-- ACTIONS -->
    <div class="card">
      <div class="card-body" style="display:flex;gap:10px;flex-wrap:wrap">
        <button class="btn btn-gold" onclick="validerEthique()">✅ Valider &amp; Documenter l'analyse</button>
        <button class="btn btn-out" onclick="resetEthique()">🔄 Recommencer l'analyse</button>
      </div>
    </div>

  </div>

  <!-- ══════════ SANCTIONS ══════════ -->
  <div class="panel" id="panel-sanctions">
    <div class="card">
      <div class="card-head"><h3>🔍 Vérification des Personnes Sanctionnées</h3><span class="badge" id="dbBadge">326 entrées ONU</span></div>
      <div class="card-body">
        <div class="alert alert-info" style="margin-bottom:12px">
          <span class="alert-icon">🔍</span>
          <div>
            <strong>À quoi sert cette vérification ?</strong><br>
            Avant d'accepter un client, vous devez contrôler que son nom ne figure pas sur la liste des personnes sanctionnées (gel d'avoirs, embargo). C'est une obligation légale (Loi CI 2016-992). Vérifiez le client <strong>et chaque bénéficiaire effectif</strong>.<br><br>
            <strong>Mode d'emploi :</strong> Tapez un nom dans le champ, cliquez "Vérifier". Si un résultat apparaît, lisez la fiche et choisissez : <em>Négatif</em> (pas la même personne), <em>Faux positif</em> (homonymie confirmée), ou <em>Match confirmé</em> (même personne). En cas de match, arrêtez la mission et contactez la CENTIF immédiatement.
          </div>
        </div>
        <div class="alert alert-warn"><span class="alert-icon">⚠️</span><div><strong>Obligation de mise à jour continue.</strong> Importez régulièrement la base actualisée.</div></div>
        <div class="thresh-row">
          <label>Seuil :</label>
          <input type="range" min="60" max="100" value="80" id="threshold" oninput="document.getElementById('thrVal').textContent=this.value+'%'">
          <span class="thresh-val" id="thrVal">80%</span>
          <input type="text" id="operateur" placeholder="Opérateur" style="border:1.5px solid var(--g2);border-radius:6px;padding:6px 11px;font-size:12px;max-width:200px">
        </div>
        <div class="search-row">
          <div class="search-wrap"><span class="s-icon">🔎</span><input type="text" id="searchInput" placeholder="Nom complet à vérifier…" onkeyup="if(event.key==='Enter')doSearch()"></div>
          <button class="btn btn-navy" onclick="doSearch()">Vérifier</button>
          <button class="btn btn-out" onclick="verifyFromKYC()">📋 Depuis KYC</button>
        </div>
        <div id="searchResults"></div>
        <div id="decBtns" style="display:none;padding-top:10px;border-top:1px solid var(--g2);margin-top:10px">
          <div class="dec-row">
            <button class="btn btn-green btn-sm" onclick="saveDecision('NÉGATIF')">✅ Négatif confirmé</button>
            <button class="btn btn-sm" style="background:#C8870A;color:#fff" onclick="saveDecision('FAUX POSITIF')">⚠️ Faux positif</button>
            <button class="btn btn-red btn-sm" onclick="saveDecision('MATCH CONFIRMÉ')">🚫 Match confirmé</button>
          </div>
        </div>
      </div>
    </div>
    <div class="card">
      <div class="card-head"><h3>🗄️ Gestion de la Base Sanctions</h3></div>
      <div class="card-body">
        <div class="alert alert-info"><span class="alert-icon">📋</span><div>Importez un fichier <strong>XLSX/XLSM</strong> avec une feuille <code class="mono">SanctionsDB</code> et les colonnes : NomComplet | Alias | DateNaissance | Nationalité | SourceListe | Références | Motif | Date d'actualisation</div></div>
        <div class="drop-zone" onclick="document.getElementById('impFile').click()">
          <div style="font-size:28px">📂</div>
          <p><strong>Cliquer pour importer une nouvelle base</strong></p>
          <p class="small muted mt8">Formats : .xlsx, .xlsm</p>
          <input type="file" id="impFile" accept=".xlsx,.xlsm,.xls" style="display:none" onchange="importBase(this)">
        </div>
        <p class="small muted mt8">Base : <strong id="dbMeta">326 entrées</strong> · <span id="dbMAJ">Fichier d'origine</span></p>
      </div>
    </div>
    <div class="card">
      <div class="card-head"><h3>📜 Historique des Vérifications</h3>
        <button class="btn btn-out btn-sm" style="margin-left:auto" onclick="exportHist()">💾 Exporter CSV</button>
      </div>
      <div style="overflow-x:auto;max-height:280px;overflow-y:auto">
        <table class="dtable"><thead><tr><th>Horodatage</th><th>Opérateur</th><th>Nom vérifié</th><th>Statut</th><th>Score</th><th>Source</th><th>Références</th></tr></thead>
        <tbody id="histBody"><tr><td colspan="7" style="text-align:center;padding:18px;color:var(--g3)">Aucune vérification</td></tr></tbody></table>
      </div>
    </div>
  </div>


  <!-- ══════════ BASE DOSSIERS ══════════ -->
  <div class="panel" id="panel-base">
    <div class="card">
      <div class="card-head"><h3>🗄️ Base dossiers — Enregistrements locaux</h3><span class="badge" id="baseDossierCount">0 dossier</span></div>
      <div class="card-body">
        <div class="alert alert-info"><span class="alert-icon">ℹ️</span><div>Chaque clic sur <strong>“Sauvegarder + PDF”</strong> enregistre les réponses dans cette base locale du navigateur, par dossier, puis génère une fiche récapitulative PDF. Vous pouvez ensuite rouvrir, rechercher, supprimer ou réexporter un dossier.</div></div>
        <div class="search-row">
          <div class="search-wrap"><span class="s-icon">🔎</span><input type="text" id="baseSearchBox" placeholder="Rechercher par client, référence, secteur, collaborateur…" oninput="renderBaseDossiers()"></div>
          <button class="btn btn-out" onclick="renderBaseDossiers()">🔄 Actualiser</button>
          <button class="btn btn-red" onclick="clearDossierBase()">🗑 Vider la base</button>
        </div>
        <div id="baseEmpty" class="empty-state" style="display:none;padding:34px 20px">
          <div class="es-ico">🗂️</div>
          <h3>Aucun dossier enregistré</h3>
          <p>Remplissez un dossier, puis cliquez sur <strong>“Sauvegarder + PDF”</strong>. Il apparaîtra automatiquement ici.</p>
        </div>
        <div class="dos-grid" id="baseDossierGrid"></div>
      </div>
    </div>
  </div>

  <!-- ══════════ EXPORT ══════════ -->
  <div class="panel" id="panel-export">
    <div class="card">
      <div class="card-head"><h3>📤 Export &amp; Constitution du Dossier de Conformité</h3></div>
      <div class="card-body">
        <div class="alert alert-info mb0"><span class="alert-icon">ℹ️</span><div>Fichiers générés localement dans votre navigateur. Aucune donnée transmise à un serveur.</div></div>
        <div style="background:var(--g1);border-radius:8px;padding:14px;margin:14px 0">
          <strong class="small muted" style="text-transform:uppercase;letter-spacing:1px;display:block;margin-bottom:9px">Récapitulatif</strong>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:5px;font-size:13px" id="expSummary">
            <div>Client : <strong id="expClient">—</strong></div>
            <div>Mission : <strong id="expMission">—</strong></div>
            <div>Secteur activité : <strong id="expSecteur">—</strong></div>
            <div>Niveau risque : <strong id="expRisque">—</strong></div>
            <div>Vigilance : <strong id="expVigilance">—</strong></div>
            <div>Vérifications : <strong id="expVerif">0</strong></div>
          </div>
        </div>
        <button class="btn btn-out btn-sm" onclick="refreshExp()" style="margin-bottom:14px">🔄 Actualiser</button>
        <div class="exp-grid">
          <div class="exp-card" onclick="exportKYC()"><div class="eico">📄</div><h4>Rapport KYC (.xlsx)</h4><p>Formulaire KYC complet avec profil de risque</p></div>
          <div class="exp-card" onclick="exportCarto()"><div class="eico">🗺️</div><h4>Cartographie des Risques (.xlsx)</h4><p>Description activité, notation axes, score, décision ABR</p></div>
          <div class="exp-card" onclick="exportQuestionnaire()"><div class="eico">📊</div><h4>Questionnaire Acceptation (.xlsx)</h4><p>Fiche d'acceptation complète avec décision finale</p></div>
          <div class="exp-card" onclick="exportSanctions()"><div class="eico">🔍</div><h4>Vérifications Sanctions (.xlsx)</h4><p>Historique horodaté des criblages</p></div>
          <div class="exp-card feat" style="grid-column:1/-1" onclick="saveDossier()"><div class="eico">📄</div><h4>Fiche récapitulative PDF + Base</h4><p>Enregistre les réponses dans la base dossiers et télécharge une fiche PDF complète</p></div>
        </div>
      </div>
    </div>
  </div>

  </div><!-- content -->
</div><!-- main -->
</div><!-- app -->
<div class="toast" id="toast"></div>

<script src="script.js"></script>

<!-- ═══ LOGIN OVERLAY ═══ -->
<div class="login-overlay" id="loginOverlay">
  <div class="login-card">
    <div class="login-brand">2AàZ</div>
    <div class="login-sub">Conformité LBC / FT / FP · OEC-CI</div>
    <div style="font-size:13px;color:var(--g4);margin-bottom:20px;line-height:1.5">Choisissez votre profil pour accéder à l'application.</div>

    <!-- Collaborateur -->
    <button class="role-btn" onclick="chooseCollab()">
      <span class="rb-ico">🧑‍💼</span>
      <div>
        <div class="rb-lbl">Collaborateur</div>
        <div class="rb-sub">Saisie et gestion de vos dossiers clients</div>
      </div>
    </button>

    <!-- Responsable -->
    <button class="role-btn rb-resp" onclick="showPinPrompt()">
      <span class="rb-ico">👔</span>
      <div>
        <div class="rb-lbl">Responsable — Accès restreint</div>
        <div class="rb-sub">Vue consolidée de tous les dossiers · Code PIN requis</div>
      </div>
    </button>

    <!-- PIN prompt (responsable) -->
    <div class="pin-wrap" id="pinWrap">
      <div style="font-size:12px;font-weight:700;color:var(--navy);margin-bottom:8px;text-align:center">🔐 Saisissez le code PIN Responsable</div>
      <input type="password" id="pinInput" maxlength="6" placeholder="● ● ● ●" oninput="this.value=this.value.toUpperCase().replace(/[^A-Z0-9]/g,'')" onkeydown="if(event.key==='Enter')verifyPin()">
      <div class="pin-error" id="pinError">Code PIN incorrect. Réessayez.</div>
      <button class="btn btn-gold" onclick="verifyPin()">Accéder au tableau de bord →</button>
      <button class="btn btn-out" style="width:100%;margin-top:6px;justify-content:center" onclick="hidePinPrompt()">← Retour</button>
    </div>

    <!-- Nom collaborateur (shown after collab click) -->
    <div class="collab-name-wrap" id="collabNameWrap" style="display:none">
      <div style="font-size:12px;font-weight:700;color:var(--navy);margin-bottom:6px">Votre nom (apparaîtra sur les dossiers)</div>
      <input type="text" id="collabNameInput" placeholder="Ex : KOUAME Yves" onkeydown="if(event.key==='Enter')enterCollab()">
      <div class="drive-setup-badge" id="driveSetupBadge">
        📁 <span id="driveBadgeText">Dossier Drive partagé non configuré — les fiches PDF seront téléchargées et la base locale sera utilisée</span>
      </div>
      <div style="display:flex;gap:8px;margin-top:12px">
        <button class="btn btn-out" onclick="pickDriveFolder()" style="flex:1;justify-content:center;font-size:12px">📂 Choisir le dossier Drive</button>
        <button class="btn btn-gold" onclick="enterCollab()" style="flex:1;justify-content:center">Démarrer →</button>
      </div>
    </div>

  </div>
  <div style="color:rgba(255,255,255,.25);font-size:11px;margin-top:20px">OEC-CI · Loi CI 2016-992 · v4.0 · 2025</div>
</div>

<!-- ═══ RESPONSABLE VIEW ═══ -->
<div id="view-responsable">
  <div class="resp-topbar">
    <div>
      <div class="resp-brand">2AàZ <span style="font-size:13px;opacity:.6">— Vue Responsable</span></div>
      <div class="resp-brand-sub">Tableau de bord consolidé · Tous les dossiers collaborateurs</div>
    </div>
    <div class="resp-topbar-right">
      <span id="respAutoStatus" style="font-size:11px;color:rgba(255,255,255,.45)"></span>
      <button class="btn btn-out btn-sm" style="background:rgba(255,255,255,.08);border-color:rgba(255,255,255,.2);color:#fff;font-size:12px" onclick="respRefresh()" title="Recharge les dossiers depuis le dossier Drive sélectionné">🔄 Actualiser</button>
      <button class="btn btn-out btn-sm" style="background:rgba(255,255,255,.08);border-color:rgba(255,255,255,.2);color:#fff;font-size:12px" onclick="respPickFolder()">📂 Choisir le dossier Drive</button>
      <button class="btn btn-out btn-sm" style="background:rgba(255,255,255,.08);border-color:rgba(255,255,255,.2);color:#fff;font-size:12px" onclick="exportRespConsolide()">📊 Export consolidé</button>
      <button class="btn btn-out btn-sm" style="background:rgba(255,255,255,.08);border-color:rgba(255,255,255,.2);color:#fff;font-size:12px" onclick="respLogout()">🔒 Déconnexion</button>
    </div>
  </div>

  <div class="resp-content">
    <!-- Drive banner -->
    <div class="drive-banner" id="respDriveBanner" style="display:none">
      <span style="font-size:20px">📁</span>
      <div><strong id="respDriveName">Dossier Drive connecté</strong><br>
      <span style="color:var(--g4)">Lecture de la base locale + anciens JSON · <span class="auto-save-dot"></span>Synchronisé</span></div>
      <button class="btn btn-out btn-sm" style="margin-left:auto" onclick="respRefresh()">🔄 Actualiser</button>
    </div>

    <!-- KPI row -->
    <div class="kpi-row" id="respKpiRow">
      <div class="kpi"><div class="kpi-val" id="rKpiTotal">0</div><div class="kpi-lbl">Dossiers</div></div>
      <div class="kpi k-alert"><div class="kpi-val" id="rKpiEleve">0</div><div class="kpi-lbl">Risque élevé</div></div>
      <div class="kpi k-warn"><div class="kpi-val" id="rKpiMoyen">0</div><div class="kpi-lbl">Risque moyen</div></div>
      <div class="kpi k-ok"><div class="kpi-val" id="rKpiFaible">0</div><div class="kpi-lbl">Risque faible</div></div>
      <div class="kpi k-alert"><div class="kpi-val" id="rKpiMatchs">0</div><div class="kpi-lbl">Matchs sanctions</div></div>
      <div class="kpi k-alert"><div class="kpi-val" id="rKpiCrit">0</div><div class="kpi-lbl">Alertes critiques</div></div>
    </div>

    <!-- Dossiers card -->
    <div class="card">
      <div class="card-head">
        <h3>📋 Dossiers collaborateurs</h3>
        <span id="respDosCount" style="margin-left:8px;background:var(--gold);color:var(--navy);font-size:11px;font-weight:700;padding:2px 9px;border-radius:20px;"></span>
        <span style="margin-left:auto;font-size:11px;color:rgba(255,255,255,.4)" id="respLastUpdate"></span>
      </div>
      <div class="card-body">
        <!-- No folder -->
        <div id="respNoFolder" class="empty-state">
          <div class="es-ico">📁</div>
          <h3>Aucun dossier chargé</h3>
          <p>La vue responsable lit d'abord la <strong>base locale</strong>. Le bouton Drive reste disponible pour relire d'anciens dossiers JSON si vous en avez déjà.<br><br>
          <span style="font-size:12px;color:var(--g4)">Les collaborateurs sauvegardent leurs dossiers via <strong>"💾 Sauvegarder + PDF"</strong> : la fiche PDF est générée et les données restent récupérables dans la base.</span></p>
          <button class="btn btn-gold" style="margin-top:16px" onclick="respPickFolder()">📂 Choisir le dossier Drive partagé</button>
        </div>
        <!-- Dossiers loaded -->
        <div id="respWithDossiers" style="display:none">
          <div class="filters">
            <button class="filter-btn on" onclick="setRespFilter('all',this)">Tous</button>
            <button class="filter-btn" onclick="setRespFilter('Élevé',this)">🚨 Élevé</button>
            <button class="filter-btn" onclick="setRespFilter('Moyen',this)">⚠️ Moyen</button>
            <button class="filter-btn" onclick="setRespFilter('Faible',this)">✅ Faible</button>
            <button class="filter-btn" onclick="setRespFilter('alerts',this)">🚨 Alertes critiques</button>
            <button class="filter-btn" onclick="setRespFilter('sanctions',this)">🔍 Matchs sanctions</button>
            <div class="search-wrap">
              <span class="s-ico">🔎</span>
              <input type="text" id="respSearchBox" placeholder="Nom client, secteur, collaborateur…" oninput="renderRespCards()">
            </div>
          </div>
          <div class="dos-grid" id="respDosGrid"></div>
        </div>
        <div id="respEmptyDossiers" class="empty-state" style="display:none">
          <div class="es-ico">🗂️</div>
          <h3>Aucun dossier trouvé</h3>
          <p>La base locale est vide et aucun ancien JSON n'a été trouvé dans le dossier sélectionné.<br><br>
          <strong>Pour qu'un dossier apparaisse ici :</strong> un collaborateur doit cliquer sur <strong>"💾 Sauvegarder + PDF"</strong>. Le dossier sera enregistré dans la base et la fiche PDF sera générée.</p>
        </div>
      </div>
    </div>
  </div>

  <!-- Detail modal -->
  <div class="resp-modal-overlay" id="respModalOverlay" style="display:none" onclick="if(event.target===this)closeRespModal()">
    <div class="resp-modal">
      <div class="resp-modal-head">
        <h2 id="respModalTitle">Dossier</h2>
        <button class="btn btn-out btn-sm" onclick="exportCurrentDossierPDF()" style="margin-right:8px;background:rgba(255,255,255,.1);border-color:rgba(255,255,255,.2);color:#fff">📄 Export PDF</button>
        <button class="resp-modal-close" onclick="closeRespModal()">✕</button>
      </div>
      <div class="resp-modal-body" id="respModalBody"></div>
    </div>
  </div>
</div>


<div class="resume-banner" id="resumeBanner" style="display:none">
  <div>📋 <strong>Dossier en cours retrouvé</strong><br>
  <span id="resumeInfo" style="font-size:11px;opacity:.7"></span></div>
  <div class="rb-btns">
    <button onclick="resumeDossier()" class="btn btn-gold btn-sm">Reprendre</button>
    <button onclick="discardResume()" class="btn btn-out btn-sm" style="background:rgba(255,255,255,.1);border-color:rgba(255,255,255,.2);color:#fff">Nouveau</button>
  </div>
</div>

</body>
</html>
