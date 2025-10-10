# Outreach_Automation

This repository serves to document automation scripts used by the team.
Brief description of each file:

### 1. Mastersheet_Sync.gs
Collects data from all sheets (except Mastersheet, ORM and a few other exclusions), and appends it to / updates values
in the Mastersheet (specifically updates POC name and Company Status in the Mastersheet)

### 1a. Mastersheet_Sync_And_Color.gs
Performs conditional colouring (Red, Orange or Yellow) for companies (refer file for specifics).
Modifies all sheets when companies lost is modified, else only modifies the edited row.
Also contains code to sync to mastersheet.

### 2. Build_Clashes_Summary.gs
From the ORM sheet, collects a list of clashes, and writes them into the Clashes Summary sheet (overwrites existing data)/
Data is organised by department, and contains list of clashing companies with that department along with a count.

### 3. Build_Companies_Lost.gs
From data in "Copy of Clashes Summary", generate a sheet "Companies Lost" that contains a series of team names
along with the list of companies lost that team has lost below it.

### 4. Sectorwise_Sync.gs
From the ORM sheet, reads all companies and adds each company's data into the sheet of its corresponding sector.
Each sector will have exactly one sheet which will contain a row for each company in that sector.

### 5. Sectorwise_Sync_Across_POC_Sheets.gs
For each team member, update the sector for each of their companies based on the corresponding value in the ORM sheet.

### 6. Market_Research_Scorer.gs
For each sector sheet, iterate through each company and generates a score (based on metrics mentioned in the column, refer code).
Ranks the companies in the sheet by score.

### 7. Value_Normalization.gs
Generates an "ORM - Normalized" sheet from the "ORM" sheet having normalised all company valuations and CTCs
into "Million USD" and "LPA (INR)" respectively.

### 8. Sync_Allocations.gs and Sync_Allocations_Old.gs
Take data from the sectorwise organised spreadsheet and sync changes with a POC-wise organised spreadsheet:
1. Reallocate - move company from one team member to another
2. Delete - delete company from the corresponding member's sheet
3. New Allocation - add the company's details to the corresponding member's sheet

### 9. Log_Duplicates_By_Name.gs and Log_Duplicates_Only_Count.gs
Take data from a specified list of sheets and log every instance of a company name appearing multiple times
(Log_Duplicates_By_Name.gs also keeps track of a list of sheets in which the duplicate name appears)

### 10. Contact_Extraction_Sync.gs
From each team member's sheet, collect data of all companies with missing contact info and add it to a sheet 
"Contacts need to be extracted".

### 11. Count_Clashes.gs
Goes through "Teamwise Companies". For each team, add to its header the count of its companies that clash with others (based on the "Clashes / Comments" column)

### 12. Delete_Clashes.gs
In the "Clashes" sheet, for each name marked in yellow, delete every instance of the company from all other teams' columns.
Also, append this company to the corresponding team's column in "Companies Lost". 

### 13. Update_Verdict.gs
For every verdict in the "Verdicts" sheet, write the verdict in "Teamwise Companies" at every instance of the company in "Teamwise Companies" (mainSheet)