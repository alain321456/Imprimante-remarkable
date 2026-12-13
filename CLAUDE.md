# Imprimante reMarkable — instructions pour Claude Code

Macro Word (« imprimante ») qui envoie le document actif sur la reMarkable Paper Pro : pages d'origine avec surlignage + étiquette
orange là où il y a des commentaires, puis après chaque page commentée une page listant ces commentaires l'un au-dessus de l'autre.
Dépôt autonome `alain321456/imprimante-remarkable`, cloné sur le PC dans `C:\Users\ALVEI32\Outils perso\Imprimante remarkable`
(extrait de Personal-projects le 2026-12-13). Projet distinct de l'agent de tâches (dépôt Personal-projects, dont on copie seulement
l'envoi reMarkable ; son jumelage est réutilisé via `config.json` → `jeton_remarkable`) ; à terme, première étape de la boucle de révision
Word ↔ reMarkable (les pages ajoutées portent la marque `imprimante-remarkable · commentaires` et sont listées dans
`data/envois/*.json` → `resume.pages_commentaires`, pour pouvoir les retirer au retour).

**État (2026-12-13) : code complet, tests Python verts sous Linux. À vérifier sur le PC Windows : installation de la macro, positions
renvoyées par Word (`Information(5/6)`), export PDF sans marques, envoi.**

## Chaîne
1. `word/ImprimanteRemarkable.bas` (dans Normal.dotm) : affichage Page + « Aucune marque » + version finale, relève pour chaque
   commentaire la page physique et la position (points depuis le haut gauche, haut de ligne) du 1er et du dernier caractère de la portée,
   écrit `commentaires.json` (UTF-8) puis exporte `document.pdf` (`wdExportDocumentContent`) **dans le même état d'affichage**,
   rétablit l'affichage, lance `pythonw imprimer.pyw --job <dossier>`.
2. `app/marquage.py` : retrouve les caractères du PDF (pypdfium2, boîtes « loose ») les plus proches des points Word, surligne de l'un à
   l'autre (lignes limitées entre la 1re et la dernière ligne commentée), étiquette « n · initiales » au bout de la ligne où commence le commentaire (rien n’est déplacé) ; pages de commentaires (reportlab,
   Arial si présent) ; fusion pypdf. Les réponses sont groupées sous leur commentaire ; numéros 1..n sur la copie imprimée.
3. `app/imprimer.py` : copie dans `data/envois/`, envoi par `app/remarkable.py` (copie de celui de Personal-projects/agent-taches : garder les deux
   alignés), repli à la racine si `SyncFormatError`, boîte de message (succès 4 s, échec jusqu'à OK).

## Contraintes
- Aucune fenêtre de commande à l'usage (pythonw) ; jamais d'arrêt silencieux : journal `data/logs/imprimante.log` + boîte de message.
- Le document Word n'est jamais modifié ni enregistré par la macro ; l'affichage est toujours rétabli, même en cas d'erreur.
- Couleurs des marques : ni rouge ni bleu (réservés aux annotations manuscrites : rouge = corrections, bleu = commentaires).
- Ne jamais committer `data/`, `config.json`, `.venv/`. Ne pas recopier le jeton reMarkable.
- Identifiants et commentaires de code en anglais (sauf VBA, en français) ; messages et UI en français.

## Commandes
- Installer : `powershell -ExecutionPolicy Bypass -File .\installer.ps1` (Word fermé)
- Tests : `.venv\Scripts\python -m pytest -q`
- Refaire un PDF sans envoi : `.venv\Scripts\python -m app --job "<dossier>" --sans-envoi`
