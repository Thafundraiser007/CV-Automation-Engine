# CV Automation Engine

![Generated CV validation showing an automatically inserted certification](images/testing/11-generated-cv-test-result.png)

A Python-based CV automation project that updates selected sections of an existing Microsoft Word CV from structured YAML data while preserving the original document structure and formatting.

The project is designed around a **master-template workflow**. Instead of rebuilding a CV from scratch every time a new project, certification, or technical skill is added, the automation reads the existing Word document, replaces only selected sections, and writes a new CV to an output directory.

The public repository deliberately **does not include the private `master_cv.docx` or generated CV files**. Those remain local and are excluded through `.gitignore`.

---

## Project Overview

The goal of this project was to automate a repetitive CV-maintenance task without losing the structure and appearance of the original Word document.

The implementation includes:

* Python-based Microsoft Word document editing with `python-docx`
* YAML files for projects, certifications, professional development, projects in progress, and technical skills
* Section-aware replacement using the CV's existing headings
* Preservation of project hyperlink styling and technical-skill formatting
* A configurable project limit to prevent the CV from growing indefinitely
* Optional PDF export through LibreOffice when available
* Windows batch files for one-click setup and CV generation
* GitHub repository discovery using the GitHub API
* Automatic detection of public repositories tagged with `cv-project`
* Protection of the private master CV and generated output through `.gitignore`

> **Privacy design note:** The automation engine is safe to publish, but the real master CV may contain personal information. `master_cv.docx` and the `output/` directory are intentionally excluded from this public repository.

---

## Project Environment

| Component | Role |
|---|---|
| Python 3 | Automation runtime |
| `python-docx` | Reads and updates the Microsoft Word CV |
| PyYAML | Loads structured CV data from YAML files |
| Microsoft Word | Master CV format and final DOCX review |
| GitHub API | Discovers repositories tagged for CV inclusion |
| LibreOffice | Optional headless DOCX-to-PDF conversion |
| Windows batch files | One-click setup, update, and GitHub sync workflows |
| `master_cv.docx` | Private local master template — not stored publicly |
| `data/*.yaml` | Editable source data for dynamic CV sections |
| `output/` | Generated CV files — not stored publicly |

---

## Architecture

```mermaid
flowchart TD
    A[Private master_cv.docx] --> D[generate_cv.py]
    B[YAML data files] --> D
    C[GitHub repositories tagged cv-project] --> E[sync_github.py]
    E --> F[data/projects.yaml]
    F --> D
    D --> G[Updated DOCX]
    G --> H{LibreOffice available?}
    H -->|Yes| I[Updated PDF]
    H -->|No| J[Keep DOCX and show warning]
```

The normal workflow is:

```text
New project / certification / skill
        ↓
Update YAML data
        ↓
generate_cv.py
        ↓
Read private master_cv.docx
        ↓
Replace selected CV sections only
        ↓
output/JAMILL-NAIPAO-CV.docx
        ↓
Optional PDF conversion
```

For GitHub projects:

```text
Public GitHub repository
        ↓
Topic: cv-project
        ↓
sync_github.py
        ↓
data/projects.yaml
        ↓
generate_cv.py
        ↓
Updated CV
```

---

# 1. Keeping the Original CV as the Master Template

The core design decision was to keep the existing Word CV as the source document instead of generating an entirely new layout.

The generator searches for known section headings and updates only the content between those headings. Version 1 can update:

```text
PROJECTS & TECHNICAL LABS (GitHub)
PROJECTS IN PROGRESS
CERTIFICATIONS
PROFESSIONAL DEVELOPMENT
TECHNICAL SKILLS
```

Sections such as identification, professional summary, professional experience, education, hobbies, references, the photo, and the overall document layout remain part of the master document.

![Project folder during testing](images/testing/09-project-folder-during-test.png)

The master file remains separate from generated output:

![Master CV file check](images/testing/10-master-cv-file-check.png)

The public GitHub package excludes the real master CV so personal details are not accidentally committed.

---

# 2. First-Time Setup

The project includes `SETUP-ONCE.bat` for Windows. It checks for the Python launcher and installs the required packages from `requirements.txt`.

When the downloaded batch file was first run, Windows displayed its normal security confirmation:

![Windows security warning when starting setup](images/testing/01-setup-security-warning.png)

After allowing the script to run, the required Python packages were checked/installed and the setup completed successfully:

![Successful first-time setup](images/testing/02-setup-complete.png)

The required Python packages are:

```text
python-docx>=1.1.0
PyYAML>=6.0
```

---

# 3. Generating an Updated CV

After setup, `UPDATE-CV.bat` runs `generate_cv.py`.

Windows may display the same downloaded-file warning the first time the batch file is launched:

![Windows security warning for update script](images/testing/03-update-security-warning.png)

The generator successfully created a new Word CV in the `output` directory:

![DOCX generation completed](images/testing/04-docx-generation-complete.png)

During this test, LibreOffice was not installed or available in the system path. The script handled that condition without failing: the DOCX was created successfully and only PDF conversion was skipped.

The output directory was then checked to confirm that the newly generated DOCX was being written separately from the master template. The folder also contained a PDF copy from the earlier test/package; the command-window screenshot above shows that the current local run skipped fresh PDF conversion because LibreOffice was unavailable.

![Output files stored separately from the master CV](images/testing/05-output-folder.png)

---

# 4. Using YAML as the CV Data Source

The dynamic CV content is stored separately from the Python code. This makes normal updates possible without editing the automation logic itself.

For example, certifications are stored in:

```text
data/certifications.yaml
```

The existing certification data was opened in Visual Studio Code during testing:

![Certification data before the validation change](images/testing/06-certifications-yaml-before-test.png)

A temporary validation item was then added:

```yaml
- "CV tool test - Testing"
```

![Temporary test certification added to YAML](images/testing/07-test-certification-added.png)

The YAML file was saved before regenerating the CV:

![Saving the YAML update](images/testing/08-saving-yaml-change.png)

The same structured-data approach is used for:

```text
data/projects.yaml
data/projects_in_progress.yaml
data/certifications.yaml
data/professional_development.yaml
data/technical_skills.yaml
```

This separates **content** from **automation logic** and makes future CV changes easier to maintain.

---

# 5. End-to-End Validation

After the temporary certification was added to the YAML file, the CV generator was run again.

The generated Word document showed the new entry inside the existing **CERTIFICATIONS** section while retaining the surrounding CV structure:

![Generated CV showing the automatically inserted test certification](images/testing/11-generated-cv-test-result.png)

A closer view confirms that the test value was inserted immediately before the next section heading:

![Inserted test certification close-up](images/testing/12-inserted-certification-closeup.png)

This validates the core workflow:

```text
certifications.yaml
        ↓
generate_cv.py
        ↓
Locate CERTIFICATIONS heading
        ↓
Replace certification list
        ↓
Stop at PROFESSIONAL DEVELOPMENT heading
        ↓
Save new CV to output/
```

The temporary `CV tool test - Testing` entry was used only to verify the automation behavior and is not intended as a real certification.

---

# 6. Project Automation and GitHub Sync

Projects are managed through:

```text
data/projects.yaml
```

Each project can contain:

```yaml
- title: "Enterprise OSPF Redundancy Lab"
  repo_display: "Enterprise-OSPF-Redundancy-Lab"
  repo: "https://github.com/username/Enterprise-OSPF-Redundancy-Lab"
  enabled: true
  bullets:
    - "Designed a redundant OSPF topology with multiple paths between core and branch networks."
    - "Validated convergence and alternate-path failover in EVE-NG."
```

Setting:

```yaml
enabled: false
```

keeps the project in the data file but prevents it from appearing in the generated CV.

The number of displayed projects is controlled by `max_items` in `config.yaml`.

### GitHub repository discovery

`sync_github.py` checks the configured public GitHub account for repositories containing the topic:

```text
cv-project
```

New matching repositories are inserted into `data/projects.yaml`. Existing project entries are not overwritten, allowing manually refined CV bullet points to remain intact.

The complete one-click workflow is available through:

```text
SYNC-GITHUB-AND-UPDATE.bat
```

which runs:

```text
sync_github.py
        ↓
generate_cv.py
        ↓
Updated CV
```

---

# 7. Public Repository Packaging

The final working directory contains the automation code, data files, batch launchers, documentation, and screenshots:

![Final project folder](images/testing/13-final-project-folder.png)

For public GitHub use, the private Word master and generated CVs are excluded by `.gitignore`.

The important rules are:

```text
Publish automation code       → YES
Publish YAML project data      → YES, after reviewing it
Publish screenshots            → YES
Publish master_cv.docx         → NO
Publish output CV files        → NO
```

---

# Troubleshooting Performed

## Windows showed a security warning for the batch files

Windows displayed an **Open File - Security Warning** because the files came from a downloaded ZIP. The scripts were reviewed and then run normally.

## LibreOffice was not found

During testing, the generator displayed:

```text
[warning] 'libreoffice' not found; DOCX created, PDF skipped.
```

This is intentional fallback behavior. PDF generation is optional; a missing LibreOffice installation does not prevent the Word CV from being generated.

To enable PDF export, install LibreOffice and ensure the `libreoffice` command is available in the system path, or change the command in `config.yaml`.

## `master_cv.docx` is missing

The public repository does not contain a master CV for privacy reasons. Before generating a personal CV, place the real Word document in the project root using the filename:

```text
master_cv.docx
```

The generator intentionally exits rather than attempting to rebuild the layout from a PDF.

## A section heading cannot be found

The generator identifies update boundaries using heading text defined in `config.yaml`. If the master CV headings are renamed, update the matching values in `config.yaml` as well.

## GitHub sync does not detect a repository

Confirm that:

* The repository is public
* It is not a fork
* The repository topic includes `cv-project`
* Internet access to the GitHub API is available

An optional `GITHUB_TOKEN` environment variable can also be used for authenticated GitHub API requests.

---

# Useful Commands

Install dependencies manually:

```cmd
py -m pip install -r requirements.txt
```

Generate the CV:

```cmd
py generate_cv.py
```

Sync tagged GitHub projects:

```cmd
py sync_github.py
```

Sync GitHub projects and then generate the CV:

```cmd
SYNC-GITHUB-AND-UPDATE.bat
```

Generate without GitHub sync:

```cmd
UPDATE-CV.bat
```

---

# What This Project Demonstrates

This project demonstrates practical experience with:

* Python automation
* Microsoft Word document manipulation
* `python-docx`
* YAML configuration and structured data
* Separating application logic from editable content
* XML-level Word formatting manipulation where required
* Preserving existing Word paragraph and hyperlink formatting
* GitHub REST API integration
* Repository topic-based discovery
* Windows batch scripting
* File and directory automation
* Configurable application behavior
* Graceful dependency/fallback handling
* Basic privacy-aware repository design
* `.gitignore` usage for sensitive local files
* Testing changes from data source through generated document output

---

# Repository Documentation

Additional screenshot documentation is available here:

* [Screenshot Index](docs/SCREENSHOT-INDEX.md)

---

# Repository Structure

```text
CV-Automation-Engine/
│
├── README.md
├── .gitignore
├── config.yaml
├── requirements.txt
├── generate_cv.py
├── sync_github.py
├── SETUP-ONCE.bat
├── UPDATE-CV.bat
├── SYNC-GITHUB-AND-UPDATE.bat
│
├── data/
│   ├── certifications.yaml
│   ├── professional_development.yaml
│   ├── projects.yaml
│   ├── projects_in_progress.yaml
│   └── technical_skills.yaml
│
├── docs/
│   └── SCREENSHOT-INDEX.md
│
└── images/
    └── testing/
        ├── 01-setup-security-warning.png
        ├── 02-setup-complete.png
        ├── 03-update-security-warning.png
        ├── 04-docx-generation-complete.png
        ├── 05-output-folder.png
        ├── 06-certifications-yaml-before-test.png
        ├── 07-test-certification-added.png
        ├── 08-saving-yaml-change.png
        ├── 09-project-folder-during-test.png
        ├── 10-master-cv-file-check.png
        ├── 11-generated-cv-test-result.png
        ├── 12-inserted-certification-closeup.png
        └── 13-final-project-folder.png
```

Local-only files are intentionally absent from the public repository:

```text
master_cv.docx
output/
```

---

# Final Outcome

The project converts CV maintenance from a repeated manual Word-editing task into a structured automation workflow:

```text
Existing Word CV
        ↓
Private master template
        ↓
YAML-controlled projects, certifications and skills
        ↓
Python CV automation
        ↓
Preserved document structure and formatting
        ↓
New Word CV generated separately
        ↓
Optional PDF export
```

The end-to-end test confirmed that a new certification could be added to the YAML data, regenerated into the correct CV section, and displayed in the resulting Word document without manually editing that section in Word.

The GitHub integration extends the workflow further by allowing selected repositories to be discovered through the `cv-project` topic, reducing the amount of repeated data entry required as new technical projects are completed.
