# Prototype Rapid CBA Tool v2

An Excel workbook for cost-benefit analysis, adapted from the [NSW Treasury Rapid CBA Tool](https://www.transport.nsw.gov.au/system/files/media/documents/2024/NSW_Treasury_rapid_cba_tool_user_guide.pdf). Adds Monte Carlo simulation, more flexible sensitivity and scenario analysis, reusable parameter-driven calculations and automated validation and regression tests.

The goal was to see how Excel's newer functional programming features might be used to build a more powerful version of a realistic analytical model. In the revised model inputs are converted to structured records, then passed through a LAMBDA-based engine for calculation and analysis.

No VBA or other tools are needed to run the workbook, although right now it does require a bleeding-edge version of Excel (see below).

Personal project, not endorsed by NSW Treasury, accuracy not guaranteed etc.

## Contents

The workbook is designed to follow [TPG23-08, the NSW Government Guide to Cost-Benefit Analysis](https://www.nsw.gov.au/departments-and-agencies/nsw-treasury/documents-library/tpg23-08). Costs and benefits are entered by year for a base case and options. The workbook reports:

- present values (NPV, BCR and EAV) relative to the base case
- results by stage, category, year and stakeholder group (capped at 79 years)
- sensitivity cases (including delays), scenarios and switching values
- Monte Carlo results for each option (up to ~1m draws and 20 parameters)

Sensitivity cases and Monte Carlo parameters can be limited to a category, an option or a range of years. An option (or part of one) can be delayed by a number of years. During a delay the base case's matching lines stand in for the delayed lines. Monte Carlo parameters can also be one-off events (a multiplier that applies with a set probability).

Lines for health outcomes, avoided deaths, carbon, residual value, savings against the base case, price escalation and terminal value can be generated from a parameter library.

The sample data is a hypothetical hospital redevelopment (numbers are synthetic).

## Structure
```mermaid
flowchart LR
    subgraph Inputs
        PI[Primary Inputs]
        CB[Cost Inputs<br>Benefit Inputs]
        BI[Build Inputs]
        SM[Sensitivity Inputs<br>MC Inputs]
    end
    subgraph Library
        PA[Params<br>Indices]
    end
    subgraph Engine["LAMBDA modules"]
        DA[Data<br>records used by every module]
        RI[ReadInputs] --> BU[Build] --> CO[Core]
        CO --> SE[Sensitivity]
        CO --> BR[Breakdown]
        CO --> MC[MC]
        MC --> SE
        BU --> CH[Checks]
        CO --> CH
        BR --> CH
    end
    subgraph Outputs
        LI[Lines]
        RE[Report]
        ER[Extended Report]
        VA[Validation]
    end
    PI --> RI
    CB --> RI
    BI --> RI
    SM --> RI
    PA --> RI
    BU --> LI
    CO --> LI
    CO --> RE
    SE --> RE
    BR --> RE
    MC --> RE
    BR --> ER
    CH --> VA
    RE --> VA
    LI --> VA
```
The engine is built in native Excel functions (via LAMBDAs stored in the Name Manager). ReadInputs references sheet values, and the pure functions in the other modules take its values as inputs. The Data module defines the line records the other modules pass around.

Monte Carlo draws come from a seeded generator, where a single draw is shared by all options. Parameters are independent by default, an optional correlation matrix is provided (Gaussian copula):

```mermaid
flowchart LR
    SD[Seed] --> UN["Uniforms<br>L'Ecuyer combined LCG via SCAN"]
    UN --> CP[Gaussian copula<br>Cholesky, optional]
    CP --> IQ[Inverse CDF<br>per parameter]
    IQ --> MU[Line multipliers]
    IQ --> RT[Discount rate]
    IQ --> DL[Delay years]
    MU --> PV[NPV and BCR<br>every draw, all options]
    RT --> PV
    DL --> PV
    PV --> SU[Mean and percentiles]
    PV --> RC[Rank-correlation<br>shares by parameter]
    CP --> RC
```

The default of 5,000 draws should suitably minimise sampling error for many uses - but if you want to increase it, the model is pretty efficient and computation time should scale fairly linearly. Input validation currently restricts to 100k but this is arbitrary. The theoretical max is 1,048,571 draws (as the array with the draws cannot spill beyond the sheet row limit), and a million draws runs comfortably in ~4 mins on about 5MB of free RAM.

`Validation` lists checks on the inputs and results (Pass/Warn/Fail), and recalculates the headline results to compare them to the `Report`. `Golden` runs the engine on a small fixed model and compares the results with known values, including the Monte Carlo, filter and delay paths.

`LAMBDA Reference` describes each function, with the detail in `LAMBDA Import`.

## Requirements

Microsoft 365 Excel build 16.0.20729.20000 or later (requires the ENTITY function and dot notation). As at 6 December 2026 this is on the Insiders Beta Channel only.

Although not required, the Advanced Formula Environment (included in Microsoft's free [Excel Labs](https://marketplace.microsoft.com/en-us/product/wa200003696) add-in) is the recommended UI for managing the LAMBDAs (it is a lot more pleasant than the built-in Name Manager).

## Use

Fill in the input sheets in the order shown, check that `Validation` shows Pass, then read `Report` and `Extended Report`. `Build Inputs`, `Sensitivity Inputs` and `MC Inputs` are optional. Values are entered as quantity and price by year, in real base-year dollars.

The `Indices` sheet needs CPI, WPI and carbon values extended each year to cover the base year.

## Licence

Adapted from the NSW Treasury Rapid CBA Tool, licensed under CC BY 3.0 AU.

Additions by the author are licensed under GPL-3.0 and provided for educational purposes.
