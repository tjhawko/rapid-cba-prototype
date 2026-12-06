# Rapid CBA Tool v2

An Excel workbook for cost-benefit analysis, adapted from the NSW Treasury Rapid CBA Tool. The calculations are written as named LAMBDA functions. It adds Monte Carlo simulation to the original.

Personal project. Not endorsed by NSW Treasury. Accuracy is not guaranteed.

## Contents

The workbook follows TPG23-08, the NSW Government Guide to Cost-Benefit Analysis. Costs and benefits are entered by year for a base case and options. The workbook reports:

- present values, NPV, BCR and equivalent annual value, relative to the base case
- results by stage, category, year and stakeholder group
- sensitivity cases, scenarios and switching values
- Monte Carlo results for a selected option

Some lines can be generated from a parameter library: health outcomes, avoided deaths, carbon, residual value, price escalation and terminal value.

The sample data is a hospital redevelopment.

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
        RI[ReadInputs] --> BU[Build] --> CO[Core]
        CO --> SE[Sensitivity]
        CO --> BR[Breakdown]
        CO --> MC[MC]
        BU --> CH[Checks]
    end
    subgraph Outputs
        RE[Report]
        ER[Extended Report]
        VA[Validation]
    end
    PI --> RI
    CB --> RI
    BI --> RI
    SM --> RI
    PA --> RI
    CO --> RE
    SE --> RE
    BR --> RE
    MC --> RE
    BR --> ER
    CH --> VA
    RE --> VA
```

The engine is built in native Excel functions, via LAMBDAs stored in the Name Manager. ReadInputs is the only module that refers to the sheets whereas the others are pure functions that take their inputs as arguments. A further module, Data, defines the line records the other modules pass around. Monte Carlo draws come from a seeded generator, so a given seed repeats the same draws.

`Validation` lists checks on the inputs and results, each showing Pass, Warn or Fail. It also recalculates the headline results from the `Report` with ordinary formulas.

`LAMBDA Reference` describes each function and `LAMBDA Import` holds the source.

## Requirements

Microsoft 365 Excel build 16.0.20729.20000 or later, with the ENTITY function and dot notation. As at 6 December 2026 this is on the Insiders Beta Channel only.

## Use

Fill in the input sheets from left to right in the diagram, check that `Validation` shows Pass, then read `Report` and `Extended Report`. `Build Inputs`, `Sensitivity Inputs` and `MC Inputs` are optional. Values are entered as quantity and price by year, in real base-year dollars.

The `Indices` sheet needs CPI, WPI and carbon values extended each year to cover the base year.

## Limitations

- Monte Carlo parameters are drawn independently.
- Monte Carlo runs on a single option at a time.
- Tested on the Excel build above only.

## Licence

Adapted from the NSW Treasury Rapid CBA Tool, licensed under CC BY 3.0 AU.

Additions by the author are licensed under GPL-3.0 and provided for educational purposes.
