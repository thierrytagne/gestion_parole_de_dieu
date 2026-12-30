# Organisation des fichiers

Chaque dossier annuel contient le classeur financier de l'année, les éventuels classeurs d'événements et une copie du modèle `PDD_Vorlage_Etat_financier_EA_v2.xlsx`. Les résultats sont enregistrés dans `Rendu`, normalement dans un sous-dossier annuel :

```text
2025\  (classeur financier, modèle et événements)
2026\  (classeur financier, modèle et événements)
2027\  (classeur financier et modèle)
Rendu\2025\  (résultats 2025)
Rendu\2026\  (résultats 2026, dont le fichier France existant)
src\bilans\     (état général des caisses)
src\evenements\ (rapport des événements)
src\communs\    (fonctions communes)
src\rapport_sz\ (rapport financier France)
tests\ (tests)
data\  (image de référence)
```

Les anciens PDF des caisses dont l'année n'est pas précisée sont conservés directement dans `Rendu`. Pour une nouvelle année, créer son dossier et y placer le classeur financier et, si nécessaire, une copie du modèle.

# Rapport des événements

Ce programme lit les classeurs Excel d'un dossier annuel et produit un rapport PDF ou Word, sans modifier les fichiers sources.

## Utilisation

Installer Python 3.9 ou une version plus récente si nécessaire, puis installer le correcteur français local depuis ce dossier :

```powershell
py -m pip install -r requirements.txt
```

Générer ensuite le rapport :

```powershell
py src\rapport_evenements.py 2026
```

Le résultat est `Rendu\2026\rapport_evenements_2026.pdf`. Pour un rapport Word modifiable :

```powershell
py src\rapport_evenements.py 2026 --format word
```

Le résultat est `Rendu\2026\rapport_evenements_2026.docx`. Les options `--format pdf` et `--format docx` sont également acceptées ; sans option, le format est PDF. Le dossier `Rendu` et son sous-dossier annuel sont créés automatiquement. Pour une autre année, créer un dossier portant son numéro et utiliser, par exemple, `py src\rapport_evenements.py 2027 --format word` ; le rapport sera enregistré dans `Rendu\2027`. Le fichier existant du même nom est remplacé après vérification des classeurs.

Les titres d'événements et les libellés de dépenses sont corrigés automatiquement en français dans les deux formats, à l'aide d'un dictionnaire local ; aucun texte n'est envoyé sur Internet. Les modifications sont affichées dans le terminal et ne modifient pas les fichiers Excel. Pour limiter les erreurs, les mots inconnus ayant plusieurs corrections possibles sont conservés, sauf pour la restitution des accents. Vérifier les corrections : le correcteur ne comprend pas le contexte et ne corrige pas nécessairement tous les mots ni la grammaire. Pour préserver un nom propre ou un terme particulier, l'ajouter à `mots_proteges` dans la section `[orthographe]` de `config.ini`, en séparant les mots par des virgules. Les sigles écrits entièrement en majuscules dans les libellés sont conservés.

## Données prises en compte

* Tous les fichiers `.xlsx` du dossier dont le nom commence par `JJ-MM-AAAA-`, sauf les fichiers temporaires Excel. Les dates dans les noms peuvent différer de l'année du dossier : tous ces événements sont inclus et triés chronologiquement.
* Le classeur `FINANCE GROUPE PAROLE DE DIEU_GROUPE_FRANCE_2026.xlsx` (ou l'année correspondante) sert à produire une synthèse France distincte des événements. Dans l'onglet « FINANCES PAROISSE » : P16 correspond aux 70 % de la sous-zone EAA (contributions mensuelles des membres = P16 ÷ 0,70, arrondi au centime), P23 à la contribution centre de retraite Parole de Dieu, P30 aux entrées France, P60 aux sorties et P62 au solde général. Le solde doit correspondre à P30 moins P60.
* Ces cellules, le nom de l'onglet, la part de 70 % et le mois de début d'année sont modifiables dans `config.ini` sans toucher au code ; une section `[finance 2027]` permet de surcharger uniquement les valeurs qui changent pour une année donnée.
* L'année est affichée du 1er septembre N-1 au 31 août N, par exemple « Année 2026 (Septembre 2025 à Août 2026) ».
* Si ce classeur financier est absent, le rapport des événements est quand même généré avec un avertissement dans le terminal. S'il est présent mais incomplet ou incohérent, la génération s'arrête pour permettre sa correction.
* Les entrées additionnent la cellule C2 de l'onglet « Suivi des inscriptions » et les éventuelles lignes « Quête messe » ou « Quête de messe » de l'onglet budget. La quête ajoutée est détaillée dans le rapport.
* Les sorties sont lues dans la section « Service / Réalisé » de l'onglet « Suivi du budget de la journée », jusqu'à la ligne « Total des sorties ». Le détail doit correspondre au total.
* Le solde est égal aux entrées moins les sorties.
* Les lignes « centre de retraite » sont additionnées et présentées séparément, sans être ajoutées aux sorties ni déduites du solde. Si elles sont absentes, vides ou égales à zéro, elles ne sont pas affichées.
* Les demandes de messe, les autres quêtes et les ventes hors de la section des sorties ne sont pas incluses. Un montant non identifié hors de cette section est signalé dans le terminal.

Pour le dossier 2026, les avertissements concernant « Livret Adoration » du 14/12/2025 et « Carnet de chant » du 23/05/2026 correspondent à des ventes confirmées et peuvent être ignorés.

Le programme lit les dernières valeurs de formules **enregistrées** dans les classeurs ; il ne recalcule pas les formules Excel. Après toute modification, ouvrir les classeurs dans Excel, recalculer puis enregistrer avant de générer le rapport. Une formule sans valeur enregistrée ou un total incohérent bloque la production du PDF et indique le fichier à corriger. Une valeur enregistrée périmée ne peut pas toujours être détectée automatiquement.

Pour exécuter les tests : `py -m unittest discover -s tests`.

# État général des caisses

Depuis ce dossier, après installation des dépendances indiquée ci-dessus :

```powershell
py src\bilan_caisses.py 2026
```

Le programme lit `2026\FINANCE GROUPE PAROLE DE DIEU_GROUPE_FRANCE_2026.xlsx` et crée un PDF portant la date du jour, par exemple `Rendu\2026\etat_general_caisses_30-12-2026.pdf`. Pour 2025 ou toute autre année, remplacer `2026` par l'année correspondante. Le dossier de sortie est créé automatiquement. Pour remplacer le PDF du jour s'il existe déjà, ajouter `--ecraser`.

Pour choisir un autre classeur ou nom de sortie :

```powershell
py src\bilan_caisses.py 2026 --excel "2026\classeur.xlsx" --sortie "Rendu\2026\bilan.pdf"
```

La sortie doit rester dans `Rendu`. L'année reste obligatoire avec `--excel`, et elle doit être configurée dans `config.ini`. Le classeur source n'est jamais modifié.

## Règles de calcul

- Les sections `[bilan_caisses]`, `[bilan_caisses <année>]` et `[bilan_caisses_reliquats <année>]` de `config.ini` définissent les onglets, cellules et libellés de toutes les rubriques du bilan. Les cellules indiquées dans chaque liste, séparées par des virgules, sont additionnées. Une section de reliquats peut être vide.
- Dans l'onglet financier configuré, la valeur absolue de la somme des cellules `contributions` donne la contribution mensuelle. La valeur absolue de la somme `centre_finances`, augmentée de la somme signée `centre_argent` de l'autre onglet, donne la contribution du centre de retraite. `centre_argent` peut être vide.
- Dans l'onglet d'argent configuré, chaque libellé de la section des reliquats est associé à une liste de cellules ; leurs montants sont additionnés pour cette ligne. Les rubriques ne sont plus détectées automatiquement à partir des libellés du classeur.
- En 2026, `O23` figure uniquement dans la contribution du centre, pas dans les reliquats ; `O28` est également ajoutée au centre. Les deux cellules sont aussi configurées pour 2025 et 2027. Une cellule ne peut pas être utilisée dans plusieurs rubriques du même onglet : une configuration qui la compterait deux fois est refusée.
- Le total est la somme des montants affichés, arrondis au centime.
- Les rubriques dont le montant arrondi est nul ne sont pas affichées. La ligne TOTAL reste affichée même si toutes les rubriques sont nulles.

Les années 2025, 2026 et 2027 sont préconfigurées. Pour une nouvelle année, ajouter ses sections `[bilan_caisses <année>]` et `[bilan_caisses_reliquats <année>]` et vérifier toutes les références et tous les libellés. Une année non configurée provoque une erreur au lieu de choisir des cellules par défaut.

Une cellule réellement vide vaut zéro dans l'onglet d'argent ; les cellules financières configurées sont obligatoires. Le script lit les résultats de formules enregistrés dans le fichier : il ne recalcule pas les formules Excel. Avant de générer le PDF, ouvrez le classeur dans Excel, recalculez-le et enregistrez-le. En l'absence d'un résultat enregistré ou en cas d'erreur dans une cellule utilisée, le script s'arrête avec un message explicite.

Les étapes d'extraction et de mise en forme sont séparées dans `src\bilans\bilan_extraction.py` et `src\bilans\bilan_pdf.py`. L'image de référence est `data\exemple_rendu_final.jpeg`. Pour exécuter les tests du bilan : `py -m unittest discover -s tests -p "test_bilan*.py"`.

# Modèle d'état financier PDD

Le programme remplit les onglets France et Retraites SZ EA d'une copie du modèle annuel à partir du classeur financier de la même année. Les deux fichiers sources restent inchangés :

```powershell
py src\rapport_sz\rapport_france.py 2026
```

Le résultat comporte la date du jour, par exemple `Rendu\2026\PDD_Vorlage_Etat_financier_EA_v2_France_30-12-2026.xlsx`. Remplacer `2026` par le nom du dossier annuel souhaité. Si le résultat du jour existe déjà, il est protégé : ajouter `--ecraser` pour autoriser son remplacement. Les rapports des autres jours, les autres onglets et leurs valeurs enregistrées sont conservés.

Les sections `[rapport_sz]`, `[rapport_sz_finances]` et `[rapport_sz_argent]` de `config.ini` définissent les noms d'onglets et les cellules sources. Chaque clé comme `b45` désigne une cellule de destination dans France ; les cellules sources séparées par des virgules sont additionnées. Par exemple, pour ajouter une cellule au solde des quêtes, modifier `b45 = O18, O20, O24, O27` en ajoutant sa référence à la liste. Une section `[rapport_sz_argent 2027]`, ou `[rapport_sz_finances 2027]`, permet de remplacer certaines listes uniquement pour cette année.

Les soldes des quatre tableaux sont calculés à partir des entrées, sorties et soldes d'ouverture indiqués. Les trois montants des reliquats sont inscrits en B45 à B47 ; les sorties RAS restent inchangées. B53 additionne B45 à B47. B56 additionne B7, B14, B22, B31, B40 et B53 ; B22 est conservée du modèle. Les soldes sont des formules Excel avec leurs résultats enregistrés.

Pour Retraites SZ EA, la section `[rapport_sz_retraites]` associe B5 à O23 et O28, et B14 à O31 de `ARGENT_GARDE_CHEZ_MOI`. Les ouvertures B4 et B13 valent zéro. Les listes de sorties B6 et B15 sont initialement vides, donc valent zéro ; pour renseigner une sortie, ajouter ses cellules sources séparées par des virgules. Les soldes B7 et B16 et leur total B19 sont des formules avec résultats enregistrés. Une section `[rapport_sz_retraites 2027]` permet de remplacer certaines listes pour une année donnée.

Les cellules sources réellement vides valent zéro et sont signalées ; une formule sans valeur enregistrée ou une valeur invalide arrête le traitement. Le programme ne recalcule pas le classeur source : après toute modification, le recalculer et l'enregistrer dans Excel avant de lancer le rapport. Le recalcul du résultat est demandé à son ouverture dans Excel ; les éventuelles formules des autres onglets dépendant des onglets remplis peuvent conserver leurs anciennes valeurs enregistrées jusque-là.

Pour tester : `py -m unittest discover -s tests -p test_rapport_sz.py`.

