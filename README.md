# Chantier Extractor

Prototype indépendant pour les contrôleurs documentaires du BTP. Il transforme
une arborescence de plans et de fiches techniques en registre Excel filtrable.
Le scan s'appuie sur les noms et les chemins. Le contenu des fichiers reste sur
le poste et aucune connexion n'est utilisée pendant l'extraction.

## Démo Windows

Avec Python 3.10 ou plus récent, depuis ce dossier :

```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe demo.py
```

Ouvrir `SUIVI_DEMO.xlsx`. La démo utilise trois fichiers vides portant des
noms fictifs. Pour rejouer la démo, déplacer le premier classeur ou changer
son nom. Pour scanner un dossier réel :

```powershell
.\.venv\Scripts\python.exe extracteur.py "C:\Chantiers" "SUIVI_01.xlsx"
```

Le premier dossier de chaque chemin représente le projet. Le scan reconnaît
CFO, CFA, CVC et PLB dans le chemin. Les suffixes explicites comme `_REV-02`
et `_IND-B` alimentent la colonne Indice. Chaque version a sa ligne et le
classeur laisse les dates et visas à compléter. Le fichier produit ne
remplace aucun classeur existant. Si le scan rencontre un dossier inaccessible,
il signale l'erreur au lieu de produire un inventaire partiel.

Le format de sortie est XLSX. La vérification automatisée relit le classeur
avec openpyxl. Le comportement sur Excel 2010 reste à valider sur Windows.
