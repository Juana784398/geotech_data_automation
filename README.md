# Geotechnical Lab Reporting Automation System

## Overview

This project delivers an end-to-end data pipeline to automate geotechnical soil analysis and reporting. By integrating MS Access with Power Query and VBA, the system centralizes data storage, automates complex transformations, and generates standardized engineering reports.

Key objectives included eliminating manual data entry errors, streamlining the QA/QC validation process, and engineering a dynamic file-pathing system to ensure full portability across different user environments.


## Tools & Skills

* **Database & ETL:** MS Access, Power Query, Relational Database Design
* **Excel & Reporting:** Pivot Tables, Pivot Charts, Interactive Dashboards, Data Visualization
* **Automation:** VBA, Dynamic File Path Handling, Automated PDF Export
* **Data Management:** Data Validation, QA/QC Logic, Data Reporting


## Key Features & Workflow

### 1. Database Management & Relational Storage (MS Access)

* **Centralized Relational Database:** Designed an MS Access database (`tbl_LabResults`) to store geotechnical laboratory data, including Project IDs, Borehole Numbers, Sample Depths, Moisture Content, and validation status.

* **Streamlined Data Entry:** Developed a customized **Access Data Entry Form** to provide a guided interface for technicians, ensuring data is captured accurately at the source.

* **Data Validation Rules:** Implemented validation logic to ensure only realistic moisture percentage values are accepted, helping identify entry anomalies and maintain data integrity.

* **Single Source of Truth:** Established Access as the authoritative backend database while Excel serves as the reporting and visualization layer.


### 2. Dynamic Data Pipeline (Excel, Power Query & M)

* **Environment-Agnostic File Connectivity:** Eliminated "Hardcoded Path" issues by implementing a dynamic file-pathing system.
  
  * An Excel formula automatically extracts the current workbook directory.
  * The folder path is stored as a named range/parameter.
  * Power Query M-code references this variable dynamically to locate the Access database regardless of folder location or machine.

* **Access Database Integration:** Established a relational connection between Excel and the `.accdb` database for automated retrieval of laboratory records.

* **Automated ETL Workflow:** Power Query cleans, transforms, and structures raw laboratory data into a report-ready format while preserving data consistency.

* **Data-Integrity:** Data flows from Access into Excel to maintain database integrity while enabling flexible front-end reporting.


### 3. Interactive Engineering Dashboard

* **Pivot Table Processing Engine:**
  
  * A **Summary Grid** groups data by Borehole and Depth for rapid engineering comparison.
  * A **Validation Filter Layer** restricts analysis to samples that passed QA/QC validation checks.

* **Dynamic Visualizations:**  
  * **Moisture Distribution:** Clustered bar charts for cross-borehole comparison.
  * **Moisture Profile:** Line charts visualizing moisture trends relative to depth.
* **QA/QC Alert System:** Implemented Conditional Formatting to visually flag "Too Dry" or "Too Wet" errors based on engineering thresholds.

* **Interactive Slicers:** Users can instantly filter dashboards by Project ID and validation status.

* **Optimized Reporting Layout:** Dashboard objects and print settings were configured for clean single-page PDF exports while excluding UI-only controls from printed reports.


### 4. VBA Automation Engine

* **One-Click Execution:** A robust macro handles the end-to-end refresh and export process. 

* **Synchronous Refresh Logic:** Configured `.BackgroundQuery = False` to ensure all data is fully loaded from Access before the PDF is generated.


* **Smart Content Positioning:** The macro dynamically detects the final populated row and chart positions to accurately place timestamps and report metadata regardless of dataset size.

* **Legacy Cleanup:** Existing timestamps and report metadata are automatically cleared before regeneration to prevent layout corruption or overlap.

* **Dynamic Footer Automation:** Inserts a "Report Generated" timestamp automatically at runtime.

* **Automated PDF Export:** Generates professional PDF reports using the `ThisWorkbook.Path` property to ensure portable saving across systems.

## Project Structure
* [Excel Dashboard](./Geotech_Lab_Project.xlsm) — The reporting interface and VBA engine.
* [Access Database](./Trek_Geotech_Lab.accdb) — The relational data backend and entry form.
* [Sample Report](./Geotech_Summary_Sample.pdf) — An example of the final automated output.

## How to Use
1. **Setup:** Ensure the Excel Workbook and the Access Database are saved in the same folder.
2. **Data Entry:** Input results into Access via the **Data Entry Form** or direct table entry. Save and close Access.
3. **Initialization:** Open Excel; the path variable will resolve automatically.
4. **Analysis:** Use Slicers to filter by Project or Validation status.
5. **Generate:** Click the **Generate Report** button. The VBA engine will sync data, manage metadata placement, and export the PDF.

## Key Outcomes
* **Efficiency:** Replaced manual formatting with a one-click automated workflow.
* **Integrity:** Automated QA/QC flags reduced the risk of reporting analytical outliers.
* **Portability:** The system is "Plug-and-Play" across different local environments.
---
  