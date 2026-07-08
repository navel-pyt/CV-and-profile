# Laurent Nave — CV & Profile

CV interactif + exports multi-formats.

## Partager ton CV

| Format | Comment |
|---|---|
| **URL web** | https://navel-pyt.github.io/CV-and-profile/ |
| **PDF** | `.\export-cv.ps1` → `exports/Laurent-Nave-CV.pdf` |
| **DOCX** | `.\export-cv.ps1` → `exports/Laurent-Nave-CV.docx` |
| **Print** | Bouton en bas a droite sur le site, ou `Ctrl+P` |

### URL directe vers PDF (apres commit des exports)

Si tu commites les fichiers dans `exports/` :

```
https://github.com/navel-pyt/CV-and-profile/raw/main/exports/Laurent-Nave-CV.pdf
```

## Workflow local

```powershell
cd D:\Github\CV-and-profile
.\export-cv.ps1 -OpenExports
```

Puis pour publier une nouvelle version :

```powershell
git add index.html cv-images/
git commit -m "update CV"
git push
# GitHub Pages se met a jour automatiquement (1-2 min)
```

Pour partager PDF/DOCX en lien GitHub :

```powershell
git add -f exports/Laurent-Nave-CV.pdf exports/Laurent-Nave-CV.docx
git commit -m "update CV exports"
git push
```

## Prerequis

- **PDF** : Microsoft Edge (deja installe sur Windows)
- **DOCX** : Pandoc (`winget install JohnMacFarlane.Pandoc`)

## Structure

```
CV-and-profile/
├── index.html          # CV web (source principale)
├── cv-images/          # photos et visuels projets
├── export-cv.ps1       # genere PDF + DOCX
└── exports/            # fichiers generes (gitignore par defaut)
```
