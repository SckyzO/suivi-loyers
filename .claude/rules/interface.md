---
paths:
  - "interface_flet.py"
  - "tests/ui_*.py"
  - "_flet_web.py"
---
# Interface Flet (`interface_flet.py`)

Suite de la section « Architecture » de `CLAUDE.md`, chargée avec les fichiers de l'interface.

**Conventions Flet (1.0.5)** : dialogues via `page.show_dialog(dlg)` / `page.pop_dialog()` (les
anciens `page.open`/`close` n'existent plus) ; `FilePicker` est un **service** (`page.services`),
et ses `pick_files`/`save_file` sont des **coroutines** — les handlers qui les appellent sont
`async`. Les helpers de layout minuscules ont disparu : utiliser `ft.Padding/Margin/Border.*` et
`ft.Alignment.CENTER*` (majuscules), pas `ft.padding.*`. `page.launch_url()` n'existe plus
(1.0) : ouvrir une URL via le service `ft.UrlLauncher()` (coroutine, garder une référence sinon
le registre le purge). Libellé d'un bouton = `content` : l'ancien attribut `text` est ignoré
sans erreur. Bordure des champs (`TextField`/`Dropdown`) : `border=BORDURE_CHAMP` (dict
`ControlState` → `OutlineInputBorder`) ; ne pas revenir à `border_radius`/`border_color`/
`focused_border_color`, dépréciés en 1.0 et retirés en 1.3. Migration validée par captures
avant/après identiques au pixel (le rendu web a un défaut de police intermittent : refaire une
capture avant de conclure à un écart). Toute montée mineure de Flet casse l'API : la faire à
la main avec rendu (Dependabot n'accepte que les patchs). Un `TextStyle` de `text_theme` doit
porter une couleur explicite (`ft.Colors.ON_SURFACE`) sinon le texte reste blanc en thème clair.
Réglages persistés par `_charger_reglages`/`_enregistrer_reglages` (→ `%APPDATA%/SuiviLoyers/
settings.json`, écriture atomique sous verrou ; l'interface passe par `_sauver_reglages`, qui
signale un échec au lieu de l'avaler) ; la clé `verifier_maj` pilote la **vérification de mise à jour** au démarrage
(thread, API GitHub `releases/latest`, silencieuse hors-ligne, notif SnackBar + lien). La clé
`afficher_partis` (défaut `true`) mémorise le toggle « Afficher les partis » de la
table : **filtre d'affichage seulement**, le classeur garde tous les locataires. Le filtrage
vit dans des fonctions pures de module (`_filtrer_locataires`, `_partis_masques`,
`_libelle_compteur`, `_est_parti`), testées par `tests/ui_filtres.py`, comme le choix des
colonnes selon la largeur du tableau (`_colonnes_pour_largeur` : chaque colonne a une largeur
lisible `min` et un ordre de retrait `masquable` ; calibrés pour que tout tienne à la largeur
par défaut, 1180 px ; les cellules texte coupées, nom, bien, adresse et période, portent leur
valeur entière en `tooltip`) et la disposition de la barre au-dessus (`_barre_sur_une_ligne` : toggle,
recherche et « Ajouter » sur la ligne du titre, ou dessous en fenêtre étroite ; le compteur
prend la place libre pour que les commandes ne bougent pas quand son texte change ;
`_disposer_barre` déplace les mêmes contrôles, ce que Flet 1.0 gère). La clé `classeurs`
(slug du bailleur → chemin) mémorise le **dernier classeur généré**, proposé d'office à la
génération ; si le fichier choisi ne porte pas les saisies attendues (neuf, vide, autre
classeur), l'interface demande d'où les reprendre (`_cas_reprise`) puis affiche un compte
rendu (`_lignes_rapport`) : fonctions pures testées par `tests/ui_reprise.py`. La clé
`aide_vue` dit si le mode d'emploi intégré (liste `AIDE`, dont les libellés cités doivent
rester ceux de l'interface) a été lu ; sinon il s'ouvre au démarrage.

**Saisie en cours** : recopiée dans `session.json` (à côté de `settings.json`, écriture
atomique) toutes les 3 s et après chaque `_rafraichir_table`, avec un drapeau `propre` =
« déjà dans un .json ». Tout code qui charge ou écrit la config dans un .json doit appeler
`_marquer_propre(cfg)`, sinon le prochain lancement proposerait à tort une reprise. Au
démarrage, seule une session non propre et non vide est proposée (sinon formulaire vierge,
comme avant) ; la sauvegarde automatique ne démarre qu'après la réponse. Une session écartée
(refusée, ou remplacée par un chargement confirmé) part dans `saisies-mises-de-cote/`, un
fichier daté par saisie (`_archiver_session`), jamais supprimé ni écrasé ; si ce déplacement
échoue, rien n'est remplacé et la sauvegarde automatique ne démarre pas (elle effacerait la
session). Les Réglages listent ces saisies (`_saisies_mises_de_cote`, section masquée s'il n'y
en a pas) avec « Reprendre », qui passe par la même confirmation que « Charger config »
(`_confirmer_remplacement`) ; le fichier repris reste sur le disque. « Charger config » lit
le fichier via `_lire_config` : accepte une saisie mise de côté, refuse un fichier sans
bailleur ni locataire (`migrer_config`, tolérant, rendait sinon un formulaire vide).
Supprimer un locataire passe par `_demander_suppression` (confirmation). Règles pures testées
par `tests/ui_protection.py`.
