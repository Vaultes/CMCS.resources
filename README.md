# CMCS.resources
## Introduction
This repo contains Python scripts for updating data files on data.medicaid.gov. It is managed by the CMCS Web and Content Management team, an AVB Digital joint venture between Vaultes and Bixal. 

## Virtual Environment Creation

A local virtual environment should be created in the cloned directory. It will be automatically excluded from Git.

```bash
# Create the virtual environment
python3 -m venv ./venv

# Activate the virtual environment
# On Mac:
source ./venv/bin/activate

# On PC
./venv/bin/Activate.ps1
```

## Initial Package Installation

Required packages must be downloaded once the virtual environment is activated in the terminal.

```bash
# Verify the venv is active
pip --version

# If the above returns a string ex: pip 25.1.1 from...
#   continue to the next step. Otherwise, verify the venv is active in the terminal

pip install pandas openpyxl pandantic

# If pip requests an update feel free to upgrade pip. Ex:
# [notice] A new release of pip is available: 25.1.1 -> 26.1.1
# [notice] To update, run: pip install --upgrade pip
```

## Layout and Conventions

### Top-Level Scripts

The per-feed top-level file is the entry point for processing that feed. These files contain the logic to load, and format, the various feeds.

|__ CMCS.resources
    |-- NADACWeekly.py
    |-- NADACComparison.py
    |-- APMQuarterly.py
    |-- AMPMonthly.py
    |-- ...

### Per-Feed Folder

Each feed should have a top-level folder. These folders contain the feed-specific collateral required to test and validate each feed.

|__ NADAC
    |__ weekly
        |-- schema.py # This file contains the pydantic schema for the feed.
        |__ files # This folder contains the sample data used for testing and validation.
            |-- production.sample.data.csv
            |-- new.sample.data.csv
    |__ comparison
    |__ ...
    

## Ownership

Copyright © 2026 Vaultes, LLC. All rights reserved. This repository and all code in it are proprietary to Vaultes, LLC. See [LICENSE](LICENSE) and [NOTICE](NOTICE).
