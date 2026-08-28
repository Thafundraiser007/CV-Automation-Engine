# Screenshot Index

This document maps the testing screenshots used in the project README to the step they demonstrate.

| # | Screenshot | What it shows |
|---|---|---|
| 1 | [Setup security warning](../images/testing/01-setup-security-warning.png) | Windows confirmation before running `SETUP-ONCE.bat` |
| 2 | [Setup complete](../images/testing/02-setup-complete.png) | Python dependency setup completing successfully |
| 3 | [Update security warning](../images/testing/03-update-security-warning.png) | Windows confirmation before running `UPDATE-CV.bat` |
| 4 | [DOCX generation complete](../images/testing/04-docx-generation-complete.png) | Updated Word CV created; PDF skipped because LibreOffice was unavailable |
| 5 | [Output folder](../images/testing/05-output-folder.png) | Output directory showing the regenerated DOCX and an existing PDF copy stored separately from the master |
| 6 | [Certifications YAML before test](../images/testing/06-certifications-yaml-before-test.png) | Existing certification source data open in VS Code |
| 7 | [Test certification added](../images/testing/07-test-certification-added.png) | Temporary `CV tool test - Testing` validation entry added to YAML |
| 8 | [Saving YAML change](../images/testing/08-saving-yaml-change.png) | Saving the edited structured-data file |
| 9 | [Project folder during test](../images/testing/09-project-folder-during-test.png) | Local project structure including private master and output directories |
| 10 | [Master CV file check](../images/testing/10-master-cv-file-check.png) | Check of the master Word file during validation |
| 11 | [Generated CV test result](../images/testing/11-generated-cv-test-result.png) | Generated Word CV showing the inserted validation certification |
| 12 | [Inserted certification close-up](../images/testing/12-inserted-certification-closeup.png) | Close view of the inserted YAML-driven certification entry |
| 13 | [Final project folder](../images/testing/13-final-project-folder.png) | Project folder after testing and preparation for GitHub |

## Validation Sequence

```text
Run setup
   ↓
Run CV generator
   ↓
Confirm output
   ↓
Edit certifications.yaml
   ↓
Add temporary test item
   ↓
Regenerate CV
   ↓
Open generated Word document
   ↓
Confirm test item appears in CERTIFICATIONS
```

The temporary test value was used only for validation and is not a real certification.
