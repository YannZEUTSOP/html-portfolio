## Objectif
Construire un flux VBA complet pour exploiter un rapport HSE Workday (FR/EN), à partir d’un fichier de référence des filtres, et produire un classeur final "Fichier_Final_HSE" avec 4 feuilles de base, des boutons d’action, des statistiques historisées par date d’extraction, un split par Employee Type, puis deux tableaux d’analyse mis en forme.

## Entrées
- Fichier_1_HSE (1 feuille, colonnes A:D)
  - A: Site
  - B: Thématique
  - C: Formations Associées (format FR/EN séparé par "/")
  - D: Type de Formation
- Report_HSE-Digital_-_Suivi_des_formations_-Externals_-Internals_20251002_04_29_42_PM (1 feuille)
  - Entêtes en ligne 9, en FR ou EN, même ordre. Colonnes utilisées: ID, Nom, Email, Manager, Training Title, Training Type, Transcript Status, Service, Service Parent, Cost Center, Location, Employee Type.

## Sorties (Partie I – exécution principale)
- Créer/mettre à jour "Fichier_Final_HSE.xlsm" dans le même dossier que les entrées, avec 4 feuilles:
  - Suivi SANOFI: tableau de 13 colonnes (les 12 du rapport + colonne additionnelle "Thème"). Réinitialisé à chaque exécution.
  - Remplissage Manuel: titre ligne 1, boutons ligne 2 (Normalisation et Finalisation, Suppression d’indésirable), entêtes ligne 3 (mêmes intitulés que Suivi SANOFI sans "Thème"). Données à partir de la ligne 4; jamais effacées.
  - Statistiques de Formations: structure initiale avec A4="Date d’extraction", A5="GLOBAL", A6+=liste unique des Thèmes; B4="VAR".
  - Suivi des Recyclages: réservé (sans logique métier à ce stade).

## Logique d’extraction
- Détecter la langue du rapport (FR/EN) via les entêtes ligne 9.
- Pour chaque ligne de Fichier_1_HSE (dès la ligne 2):
  - Choisir la formation FR (gauche) ou EN (droite) selon la langue détectée.
  - Filtrer en mémoire le rapport sur:
    - Location (Utilisateur – Site / User – Location) == Site
    - Training Title == Formation choisie
    - Training Type == Type de Formation
  - Écrire toutes les lignes correspondantes dans Suivi SANOFI, avec la valeur de la thématique dans la colonne "Thème".

## Bouton "Suppression d’indésirable"
- Sur la feuille Remplissage Manuel, permet à l’utilisateur de sélectionner des lignes (hors 1–3) via un InputBox Type:=8, met en surbrillance, confirme, puis supprime. Option de répéter la suppression.

## Bouton "Normalisation et Finalisation"
- Étapes exécutées dans l’ordre:
  1) Fusionner les lignes uniques (ID+Nom) de Remplissage Manuel vers Suivi SANOFI; lignes ajoutées colorées en jaune.
  2) Purger Suivi SANOFI des lignes dont Cost Center contient "GEPP" (sans casse) ou l’un des motifs listés.
  3) Statistiques de Formations:
     - Lire la date/heure du rapport (cellule B4); parser FR/EN et formater en "dd/mm/yyyy hh:mm".
     - Insérer une nouvelle colonne avant "VAR" (qui recule), mettre l’en-tête avec la date.
     - Pour chaque Thème: calculer le pourcentage de complétion = moyenne des taux par formation, où le taux par formation = (nb utilisateurs "Terminé" / nb utilisateurs affectés à cette formation et ce thème), en dédupliquant par ID (au moins un enregistrement terminé suffit).
     - Remplir la ligne "GLOBAL" avec la moyenne des thèmes.
     - Mettre à jour la colonne "VAR" comme différence entre les deux dernières dates.
  4) Split par Employee Type:
     - Déplacer vers une feuille "Suivi SANOFI Intern" les lignes où Employee Type ∈ {Employee – Regular, Employee - Apprentice (Fixed term), Employee - Intern (Fixed Term)} (variantes de tirets et FR/EN pris en compte). Exclure la colonne Employee Type de cette feuille.
     - Supprimer ces lignes de Suivi SANOFI, supprimer ensuite sa colonne Employee Type et renommer la feuille en "Suivi SANOFI Contigent Worker".
  5) Mise en forme (Partie II) immédiatement pour les deux feuilles "Suivi SANOFI Intern" et "Suivi SANOFI Contigent Worker": créer deux feuilles d’analyse dédiées avec structure esthétique et coloration des statuts.

## Mise en forme (Partie II – par feuille source)
- Créer une feuille "Outil d'analyse - <NomSource>".
- Lignes 3–5, colonnes A:G fusionnées avec "Informations Collaborateurs".
- Ligne 6: entêtes A:G: ID Utilisateur, Nom du collaborateur, Mail du collaborateur, Service du collaborateur, Nom du manager, Service Parent Associés, Utilisateur - Centre de coûts.
- Colonnes de thématiques/formations à partir de H:
  - Pour chaque Thème, fusionner son libellé sur les lignes 3–5 sur autant de colonnes que de formations associées.
  - Ligne 6, écrire les intitulés de chaque formation.
- Remplissage:
  - De la ligne 7 vers le bas, recopier A:G depuis la feuille source.
  - Pour chaque (personne, thème, formation): si status = Terminé/Completed, cellule verte et vide; sinon, rouge avec le texte du statut; vide si absence.
- Traits visuels: bordure verticale épaisse avant H; entêtes gris clair; titres gras.

## Hypothèses et robustesse
- Tolérance aux variantes FR/EN, casse, accents, tirets; normalisation systématique.
- Les macros vivent dans le classeur hôte (outil) et opèrent sur Fichier_Final_HSE.xlsm; les boutons pointent vers les macros du même classeur.
- Performances: lecture en tableau du rapport, suppression groupée, dictionnaires pour déduplication.

## Opérations ré-exécutables
- Suivi SANOFI est régénérée à chaque exécution de HSE_Run.
- Remplissage Manuel conserve ses données (lignes ≥ 4) et la mise en page.
- Statistiques: chaque clic sur "Normalisation et Finalisation" ajoute une nouvelle colonne de date et met à jour VAR.
- Les feuilles d’analyse sont régénérées à chaque normalisation.

## Points à valider
- Nom exact des feuilles/cas de tirets (– vs -) sur vos rapports concrets.
- Date en B4 sur le rapport (ou variante) – adaptateur prévu mais à confirmer.
- Liste des motifs Cost Center à exclure (compléter si besoin).
