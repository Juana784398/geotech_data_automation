# Geotechnical Lab Reporting Automation System

## Project Overview

This project delivers an end-to-end data automation pipeline for geotechnical laboratory reporting using MS Access, Excel, Power Query, and VBA.

The system centralizes laboratory data storage, automates ETL workflows, and generates standardized engineering reports through a one-click reporting interface. The primary goal was to reduce manual reporting effort, improve data integrity, and create a portable reporting solution across multiple user environments.


## Key Features

- Automated synchronization between MS Access and Excel using Power Query  
- One-click VBA workflow for data refresh and PDF generation  
- Dynamic file-path resolution for cross-machine portability  
- QA/QC validation system for identifying unrealistic moisture values  
- Interactive dashboards for analyzing moisture trends across boreholes and project sites  
- Automated timestamping and metadata placement during report generation  


## Tools & Skills

- **Database & ETL:** MS Access, Power Query, Relational Database Design  
- **Automation:** VBA Macros, Automated PDF Export, Dynamic File Path Handling  
- **Excel Reporting:** Pivot Tables, Pivot Charts, Interactive Dashboards  
- **Data Management:** Data Validation, QA/QC Logic, Structured Reporting Workflows  


## System Architecture

### 1. Relational Database Backend (MS Access)

- Designed a centralized relational database tables: `tbl_LabResults` and `tbl_Projects`.  
- Created a guided Access Data Entry Form for structured laboratory input  
- Implemented validation rules to prevent unrealistic moisture percentage entries  


### 2. Automated ETL Pipeline (Power Query)

- Built automated connections between Excel and the Access database
- Developed Power Query transformations to clean and structure laboratory records  
- Engineered a dynamic path-resolution system to eliminate hardcoded file paths and enable portable deployment across multiple local environments 

### 3. Interactive Dashboard & Reporting Layer

- Built Pivot Table dashboards for depth and moisture trend analysis  
- Implemented conditional formatting to flag QA/QC anomalies.
- Added slicers for filtering by Project ID and validation status  
- Optimized dashboard layout for clean single-page PDF exports  

### 4. VBA Automation Engine

- Developed a one-click macro to automate:
  - Data refresh  
  - Metadata cleanup  
  - Timestamp insertion  
  - PDF export  

- Configured synchronous refresh logic (`.BackgroundQuery = False`) to ensure report accuracy before export  
- Added dynamic positioning logic to prevent overlapping dashboard elements during regeneration  

---

## Project Assets
  
* [Excel Dashboard](./Geotech_Lab_Project.xlsm) - The reporting interface and VBA engine.
* [Access Database](./Trek_Geotech_Lab.accdb) - The relational data backend and entry form.
* [Sample Report](./Geotech_Summary_Sample.pdf) - An example of the final automated output.

---

## Outcome

The system transforms a traditionally manual engineering reporting workflow into an automated, structured reporting solution.

This project demonstrates the ability to:
- Design relational database structures  
- Build ETL pipelines using Power Query  
- Automate reporting workflows with VBA  
- Create interactive engineering dashboards  
- Develop portable reporting systems with minimal manual intervention  
