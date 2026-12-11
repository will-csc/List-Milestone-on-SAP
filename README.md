# SAP Milestone Extractor

Simple VBA macro that connects to SAP GUI and extracts milestone data from Project Builder (CJ20N) into Excel.

## Requirements
- SAP GUI installed and running
- SAP Scripting enabled
- Excel with the macro enabled
- Sheet named **Projects** with project codes in column A (starting from row 2)
- Sheet named **Milestone List** (data will be written starting from row 2)

## How to use
1. Open the Excel file
2. Make sure SAP GUI is open and you are logged in
3. Run the macro `ListMilestones`

## Output
The **Milestone List** sheet will be filled with:
- Project code
- Milestone date
- Milestone number
- Milestone name
- Creator

## Notes
- The macro opens each project in CJ20N, navigates to the milestones, and extracts the data.
- It clears the previous content in the Milestone List sheet before running.
