# QC Quality Master App V4

A rebuilt all-in-one QC web app.

## Main functions

1. CPK / Capability
   - Cp, Cpk, CPU, CPL
   - Pp, Ppk, PPU, PPL
   - Mean, Range, StdDev.S, StdDev.P, Variance, Min, Max
   - Normality test, Histogram + Normal curve, Box Plot, Q-Q Plot
   - Non-normal capability: Empirical percentile, distribution fitting, Box-Cox

2. SPC
   - I-MR, Xbar-R, p, np, c, u charts
   - Nelson rules and Western Electric rules
   - Manual CL / UCL / LCL
   - LSL / USL / Target
   - Auto subgroup for Xbar-R

3. MSA Gage R&R
   - Crossed Gage R&R ANOVA
   - EV, AV, GRR, PV, TV
   - %Contribution, %Study Variation, %Tolerance
   - NDC Raw and NDC Reported
   - Minitab-style report charts
   - Long format and wide format auto-conversion

4. Attribute Agreement / Kappa
   - Kappa vs Standard
   - Pairwise Kappa
   - Fleiss Kappa
   - Kendall W
   - Repeatability by appraiser

5. Export
   - Combined Excel report
   - Embedded charts inside Excel
   - Charts ZIP

## Streamlit deploy settings

```text
Branch: main
Main file path: app.py
```

## Files

```text
app.py
requirements.txt
README.md
sample_data/
```
