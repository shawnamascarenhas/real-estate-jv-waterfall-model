# Real Estate JV Waterfall Model

An integrated commercial real estate acquisition and joint-venture distribution waterfall model built in Excel.

## Deliverable

The completed workbook is available at:

[Download the completed JV waterfall workbook](outputs/jv_waterfall_model/CRE_Acquisition_JV_Waterfall_Model.xlsx)

The source acquisition workbook is retained at:

`inputs/CRE_Acquisition_Model.xlsx`

## Model scope

The JV module includes:

- 90% LP and 10% GP equity contributions
- Return of capital
- 8% LP preferred return with monthly compounding
- GP catch-up
- 80% / 20% distributions until a 12% LP XIRR
- 70% / 30% distributions above the hurdle
- Interim and exit distributions
- Final-liquidation GP clawback
- LP, GP and total-JV XIRR and equity multiple
- GP promote analysis
- Performance sensitivities
- Summary and investment-memo integration
- 123 live reconciliation controls
- Seven captured boundary tests

The property acquisition Base case remains unchanged. A clearly labelled illustrative performance case demonstrates all waterfall tiers because the underlying acquisition Base case does not generate sufficient returns to activate them.

## Repository contents

- `JV_Waterfall_Model/01_JV_Structure.md` — waterfall terms, conventions and scope
- `.artifact_build/build_jv_architecture.py` — reproducible workbook builder
- `inputs/CRE_Acquisition_Model.xlsx` — source acquisition model
- `outputs/jv_waterfall_model/CRE_Acquisition_JV_Waterfall_Model.xlsx` — completed integrated model

## Rebuild

From the repository root:

```bash
python3 .artifact_build/build_jv_architecture.py
```

The builder reads the source acquisition workbook and writes the completed model to `outputs/jv_waterfall_model/`.
Repeated builds from unchanged inputs are byte-reproducible.

## Validation status

The delivered workbook was recalculated in LibreOffice, rendered to PDF for visual review, scanned for formula errors and tested against the waterfall boundary cases. At delivery:

- 123 live checks returned `OK`
- Seven captured boundary tests returned `PASS`
- No formula errors were detected

Sensitivity matrices and boundary-test results are labelled as captured outputs and should be refreshed after changing core waterfall logic or assumptions.

## Scope exclusions

The initial version excludes multiple LP or GP entities, partner defaults and dilution remedies, taxes and tax distributions, fees paid outside the waterfall, preferred equity senior to the common JV equity and ownership transfers.
