# Drillhole Assay Viewer

A browser tool for checking nickel laterite drillhole data. Load one Excel file and look through every hole's assays, stats and location on a map. No install needed.

Live app: https://haikalfp.github.io

## What it does

- Loads collar and assay data from one Excel file (.xlsx or .xlsm)
- Shows each hole's intervals with depth, elevation and assays (Ni, Fe, MgO, SiO2, Co, CaO, Al2O3, SiMa)
- Assay summary statistics per hole
- Ore calculation: ore and waste thickness and average Ni
- Downhole diagram of the assays
- Dims intervals that are already mined
- Plots collars on a map you upload: GeoTIFF in UTM Zone 51S, PDF, or PNG/JPG with manual georeferencing

## Excel format

The file needs two sheets, one with "collar" in its name and one with "assay" in its name.

- Collar sheet: `Hole ID`, `East`, `North`, `z`
- Assay sheet: `HoleID`, `From`, `To`, `Ni`, `Fe`, `MgO`, `SiO2`, `Co`, `CaO`, `Al2O3`, `SiMa`, `Zonasi`, `Topo Position`

## Built with

JavaScript, Leaflet, Chart.js, SheetJS, proj4js and pdf.js. The repo also has a desktop version in Python (`drillhole_viewer.py`, customtkinter and matplotlib).

## About me

I'm a geologist working on nickel laterite drillhole databases, Micromine and ArcGIS Pro. See my profile: https://github.com/haikalfp
