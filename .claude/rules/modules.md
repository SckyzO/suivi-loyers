---
paths:
  - "generer_suivi_loyers.py"
  - "tests/smoke.py"
---
# Modules du classeur

Suite de la section « Modules » de `CLAUDE.md`, chargée avec le moteur.

- **Documents conformes (art. 21 loi 1989)** : la **quittance** bascule en « REÇU DE PAIEMENT
  PARTIEL » (titre + corps par formule `IF`) quand le reçu ne solde pas le dû — comparaison
  sur l'**écart arrondi au centime** (`ROUND(du-recu,2)<=0`) car `Suivi_TotalDu` est calculé en
  direct avec prorata (fractions de centime) alors que `Suivi_TotalRecu` est une saisie arrondie.
  La **relance** n'annonce plus de « frais de relance » (non imputables) et la **mise en demeure**
  (`kind` dédié) cite le bail, la clause résolutoire et le commandement de payer par commissaire
  de justice. Relance + mise en demeure affichent le **reste dû cumulé** (`SUMIFS` sur le seul
  locataire, toutes périodes) ; pas de détail mois par mois (modèle à sélecteur unique). Champs
  optionnels repris sur les documents, **au bon niveau** : `iban` = **bailleur** (compte de
  réception, statique) ; `mode_paiement`, `jour_echeance`, `date_bail` = **locataire** (clauses du
  bail) — ajoutés comme colonnes du référentiel Locataires quand le module `documents` est actif,
  lus par `VLOOKUP` selon le locataire sélectionné (jamais en dur). Montants formatés via
  **`FIXED(x,2,TRUE)`** et non `TEXT(...,"0.00")` (la chaîne de format de `TEXT` est localisée :
  en Excel FR le `.` est mal interprété → 4,62 au lieu de 461,61). `date_bail` saisi en ISO est
  affiché en JJ/MM/AAAA dans le référentiel.

- **Lisibilité des graphes du tableau de bord** (`graphe()` / `_police_graphique`) : couleurs de
  séries explicites `spPr` (palette Office `4472C4`/`ED7D31`/…), axe des montants `#,##0`
  (« 25 000 », pas « 25,000.00 € »), polices 10 pt axes/légende et 14 pt gras pour le titre,
  quadrillage clair. Honoré par Excel ET LibreOffice. NB : le **« Style 1 » natif d'Excel
  (galerie 2013+) n'est PAS reproductible par programme** — openpyxl/xlsxwriter ne gèrent que les
  styles 2007 (`<c:style>` 1-48), et l'injection des parties `chartStyle` modernes ne fonctionne
  pas sur les graphes openpyxl (format « ancien »). Ne pas réessayer ; pour le Style 1 exact,
  c'est un clic manuel dans Excel (pinceau). Feature `style_excel` retirée (cul-de-sac documenté).

- **Bilan structuré** (`construire_bilan`) : titre + **évolution annuelle** (1 ligne/année,
  portefeuille) + **synthèse par locataire** (toutes années) + **un bloc détail par année**.
  Tous les blocs partagent le helper interne `bloc()` (en-tête + lignes `SUMIFS` + TOTAL surligné
  `calc` + mise en forme conditionnelle sur le Solde). Le filtrage par année passe par un critère
  `Suivi_Annee` (jamais une table figée). `construire_bilan` **renvoie les coordonnées** des blocs
  (`global`/`annuel` : hdr/first/last/total) que `construire_tableau_bord` consomme — pas de
  positions codées en dur entre les deux. Le tableau de bord lit le TOTAL global pour ses cartes
  KPI et ajoute un graphe « évolution annuelle » en plus des graphes par locataire.

- **IRL répercutée mois par mois** (`construire_irl`, Section 2 « Loyer applicable par année ») :
  modèle fermé `loyer(Y) = loyer_base × IRL_Tref(Y) / IRL_Tref(A0)`, où `A0` = 1ʳᵉ année active du
  locataire (loyer de base = fiche Locataires, colonne `loyer_nu`/`loyer_total`), `Tref` = trimestre
  dérivé de la date d'entrée (`_trimestre_de`). Indices absents → `IFERROR` retombe sur le loyer de
  base (aucune révision). La table est entièrement recalculée (aucune saisie de révision à préserver ;
  `recolter_irl` ne préserve que les indices). Elle est exposée en plages nommées `LoyerAn_Loc/Annee/
  Valeur` ; quand `modules.irl` est actif, le loyer attendu de chaque feuille locataire lit ces plages
  par `SUMIFS` (au lieu du renvoi direct à `Locataires`). **Seul le loyer est révisé**, pas les charges
  ni la CAF. Module IRL off (défaut) → renvoi direct inchangé (non-régression).
