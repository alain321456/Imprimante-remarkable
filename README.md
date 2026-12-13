# Imprimante reMarkable (Word)

Depuis Word, un raccourci envoie le document actif sur la reMarkable :

- chaque **page d'origine**, sans les bulles de Word, avec le texte commenté **surligné en jaune pâle** et, au bout de la ligne où commence le commentaire, une **étiquette orange « numéro · initiales de l’auteur »** (ex. « 2 · MT ») ;
- après chaque page commentée, une **page de commentaires** qui reprend les numéros de cette page, l'un au-dessus de l'autre : auteur, date, extrait commenté, texte du commentaire, réponses en retrait. S'il y en a beaucoup, la liste continue sur une page « (suite) ».

Les pages gardent exactement le format, les marges et la mise en page du Word : le PDF est exporté sans la zone des bulles, et les marques sont seulement dessinées par-dessus, les étiquettes dans l’espace libre au bout des lignes, sans rien déplacer. Le surlignage et les numéros n'utilisent ni le rouge ni le bleu, qui restent réservés aux annotations à la main.

## Installation (une fois)

Word fermé, dans PowerShell :

```powershell
cd "C:\Users\ALVEI32\Outils perso"
git clone https://github.com/alain321456/imprimante-remarkable.git "Imprimante remarkable"
cd "Imprimante remarkable"
powershell -ExecutionPolicy Bypass -File .\installer.ps1
```

L'installeur crée l'environnement Python, ajoute la macro `ImprimerVersRemarkable` dans `Normal.dotm` avec le raccourci **Ctrl+Alt+Maj+R**, puis demande le dossier de l'agent de tâches pour réutiliser son jumelage (Entrée = nouveau jumelage avec le code à 8 caractères de <https://my.remarkable.com/device/desktop/connect>).

Si Word ou une règle de l'organisation bloque l'ajout automatique de la macro, l'installeur l'indique et prépare `word\ImprimanteRemarkable-a-importer.bas` : dans Word, Alt+F11 › cliquer sur « Normal » › Fichier › Importer un fichier… › choisir ce fichier › fermer Word, puis relancer l'installeur (il pose alors le raccourci).

Mise à jour : `git pull` dans ce dossier, puis relancer `installer.ps1` si la macro a changé (`config.json` et `data\` sont conservés).

### Bouton dans Word (facultatif)

Fichier › Options › Barre d'outils Accès rapide › « Choisir les commandes dans » : **Macros** › `Normal.ImprimanteRemarkable.ImprimerVersRemarkable` › Ajouter › Modifier (choisir l'icône d'imprimante, nom « reMarkable »).

## Utilisation

Ouvrez le document, appuyez sur **Ctrl+Alt+Maj+R** (ou cliquez sur le bouton). Une fenêtre confirme l'envoi au bout de quelques secondes. Le document arrive à la racine de la tablette (« Mon reMarkable »), nommé `<document> · <date heure>`.

## Réglages (`config.json`)

| Clé | Défaut | Rôle |
|---|---|---|
| `dossier_remarkable` | vide | Vide = racine de la tablette ; sinon nom d'un dossier (créé s'il manque) |
| `inclure_resolus` | `true` | Montrer aussi les commentaires marqués « résolu » |
| `garder_copies` | `true` | Garder le PDF envoyé et la position des commentaires dans `data\envois\` |
| `jeton_remarkable` | vide | Chemin du `remarkable.json` de l'agent de tâches, pour réutiliser son jumelage (sinon : `data\`) |

## En cas de problème

- Journal : `data\logs\imprimante.log`.
- Fichiers préparés par Word : `%LOCALAPPDATA%\ImprimanteRemarkable\travail\` (effacés après un envoi réussi). Pour refaire le PDF sans l'envoyer :
  `.venv\Scripts\python -m app --job "<dossier de travail>" --sans-envoi`
- Un commentaire que Word ne sait pas placer (zone de texte, en-tête) est listé après la dernière page, sans marque.
- Envoi par l'API non officielle du nuage reMarkable (même code que l'agent de tâches) : une mise à jour de reMarkable peut la casser.
