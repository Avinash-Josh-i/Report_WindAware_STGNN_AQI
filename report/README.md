# WindAware STGNN reports

The main report is [WindAware_STGNN_for_AQI_Prediction.tex](WindAware_STGNN_for_AQI_Prediction.tex). The separate [Part A synopsis](PartA_Synopsis_Report.tex) uses the same campus class and figure directory.

## Build on Windows

Install a LaTeX distribution such as MiKTeX with `pdflatex` and `bibtex` available on PATH. From this directory run

```powershell
.\build.ps1           # main report
.\build.ps1 synopsis  # Part A synopsis
.\build.ps1 all       # both
```

The script runs LaTeX multiple times and BibTeX for the main report. It stops if a command fails or references remain unresolved. PDFs are written alongside their source files.

## Editing

- Project metadata lives in [vars.tex](vars.tex).
- Main report chapters, front matter and appendices live in [src/chapters](src/chapters), [src/frontmatter](src/frontmatter) and [src/backmatter](src/backmatter).
- Figures and the logo live in [src/images](src/images).
- Bibliography entries live in [references.bib](references.bib).
- The synopsis is edited directly in its own TeX file.
