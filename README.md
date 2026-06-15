# Anxiety Assessment in Autism Review

This project analyzes how well current anxiety screening and diagnostic measures work in autistic children and young people. It processes systematic review data to generate comprehensive data synthesis tables.

## Features

- Extracts and synthesizes data from systematic review Excel files
- Generates multiple output tables for analysis:
  - **data synthesis main table**: Comprehensive summary of assessment tools
  - **Counts of assessment tools**: Frequency analysis of tools used
  - **study summary table**: Summary of study characteristics with visual highlighting
  - **Frequency of measurement target**: Target measurement frequency
  - **Geographic condensation of publication**: Publication distribution by region
  - **Sample Size**: Sample size analysis
  - **Quality assessment_types**: Quality assessment categorization

## Requirements

- Python 3.8+
- pandas
- openpyxl

## Installation

```bash
pip install pandas openpyxl
```

## Usage

1. Place your input Excel file named `Systematic review data extraction.xlsx` in the project directory
2. Run the script:

```bash
python how-well-do-current-anxiety-screening-and-diagnostic-measures-work-in-autistic-children-and-young-people.py
```

3. The script will generate multiple output Excel files with the analysis results.

## Input Data Requirements

The input Excel file should contain:
- A sheet named `Data extraction- Autism` with the extracted data
- A sheet named `Synthesis framework` with the synthesis framework

## Output Files

- `data synthesis main table.xlsx`
- `Counts of assessment tools.xlsx`
- `study summary table.xlsx`
- `Frequency of measurement target.xlsx`
- `Geographic condesation of publication.xlsx`
- `Sample Size.xlsx`
- `Sample Size合计.xlsx`
- `Quality assessment_types.xlsx`

## License

This project is licensed under the Apache License 2.0 - see the [LICENSE](LICENSE) file for details.

## Contributing

Contributions are welcome! Please feel free to submit a Pull Request.
