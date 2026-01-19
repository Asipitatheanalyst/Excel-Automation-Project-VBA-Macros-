# Employee Performance & Workforce Overview  
**End-to-End HR Analytics & Automation Project (Excel + VBA)**

This project demonstrates how raw HR data can be transformed into a **reliable, automated, and decision-ready analytics system** using Microsoft Excel.

Rather than focusing only on dashboards, the project simulates a real organizational HR workflow from **controlled data entry**, to a **centralized employee database**, to **robust analysis**, and finally to an **executive-level dashboard** that remains accurate as new employees are added.

The emphasis throughout the project is on **data integrity, scalability, automation, and analytical logic**, ensuring insights do not break when the dataset grows.

---

## Table of Contents
- [Project Overview](#project-overview)
- [Problem Statement](#problem-statement)
- [Project Objectives](#project-objectives)
- [Project Structure](#project-structure)
- [Database Design](#database-design)
- [Helper Logic](#helper-logic)
- [Data Entry Form](#data-entry-form)
- [Form-to-Database Workflow](#form-to-database-workflow)
- [VBA Automation](#vba-automation)
- [Pivot Tables & Analysis Layer](#pivot-tables--analysis-layer)
- [Dashboard Overview](#dashboard-overview)
- [Key Insights](#key-insights)
- [Tools Used](#tools-used)
- [Project Summary](#project-summary)

---

## Project Overview

In many organizations, HR data is maintained across multiple spreadsheets with little structure or control.  
This leads to duplicated records, conflicting headcount figures, dashboards that break when new data is added, and heavy dependence on manual updates.

This project addresses those challenges by building a **single, automated HR analytics system inside Excel**.

The workflow starts with a protected employee data entry form that prevents users from editing the database directly. New records are automatically appended to a structured employee table. Helper logic is applied at the data level to ensure KPIs remain accurate regardless of filters or slicers.

Using this clean dataset, Pivot Tables generate insights on workforce size, employment type, performance, compensation, and bonus eligibility. These insights feed into a **one-page executive dashboard** designed for clarity and decision-making.

Automation is applied using VBA to refresh analytics and export the dashboard, ensuring the report always reflects the most current data.

---

## Problem Statement

HR teams often struggle with unreliable reporting due to:
- Manual data entry directly into databases
- Duplicate or inconsistent employee records
- KPIs changing unexpectedly due to filters
- Dashboards breaking as new data is added

As a result, answering basic questions becomes difficult:
- How many employees are truly active?
- How is the workforce distributed across departments and locations?
- Who is eligible for bonuses?
- How consistent are performance ratings?

This project solves these problems by introducing **structure, controlled data entry, analytical discipline, and automation**.

---

## Project Objectives

The goals of this project were to:

- Design a structured and scalable employee database  
- Prevent accidental edits and duplicate entries  
- Automate employee data collection using a custom form  
- Ensure stable KPI calculations without fragile filters  
- Analyze workforce data using Pivot Tables  
- Build an executive-level HR dashboard  
- Automate dashboard refresh and report export  

---

## Project Structure

The project is divided into clear functional layers:

- **Database** – Central employee dataset stored as an Excel Table  
- **Employee_Form** – Controlled interface for entering new records  
- **Pivot Layer** – Aggregation and analytical logic  
- **Dashboard** – Final reporting and visualization layer  

This separation ensures that data entry, analysis, and reporting do not interfere with one another.

---

## Database Design

The database is the foundation of the entire project and is stored as an **Excel Table** to support automation and scalability.

Each row represents one employee, while each column represents an employee attribute.

### Core Fields
- Employee_ID  
- First Name  
- Last Name  
- Gender  
- Date of Birth  
- Hire Date  
- Department  
- Role / Title  
- Employment Type  
- Location  
- Manager  
- Salary  
- Bonus Eligible  
- Performance Rating  
- Status  

To support accurate analysis, helper logic was introduced at the data level.

---

## Helper Logic

Instead of filtering Pivot Tables to calculate KPIs, a helper column called `Is_Active` was created.

This ensures:
- KPIs remain consistent across all visuals  
- Slicers do not distort key metrics  
- The model scales safely as new data is added  

### Is_Active Formula
```excel
=IF([@Status]="Active",1,0)
```

---

## Data Entry Form

To protect data integrity and prevent accidental modification of the employee database, a controlled data entry form was implemented.

Instead of allowing users to type directly into the database table, all new employee records are added through a custom **Employee Data Entry Form**. This mirrors real-world HR systems where databases are protected and data is entered through approved interfaces.

The form ensures consistency, accuracy, and long-term scalability of the dataset.

### Form Features
- Clearly labeled input fields aligned with database headers  
- Structured layout to prevent column mismatch  
- No direct access to the database table  
- Integrated with VBA for controlled submission  

---

## Form-to-Database Workflow

When the **Submit** button is clicked, a VBA macro executes a controlled sequence to safely store the data.

### Workflow Steps
1. Identify the next available row in the employee database  
2. Insert a new row into the Excel Table  
3. Copy form values as **static values** (no formulas)  
4. Automatically expand the table  
5. Clear and reset all form fields  

This workflow ensures:
- No overwriting of existing employee records  
- No broken formulas or dependencies  
- A clean and scalable data structure

<img width="765" height="454" alt="Employee Details Form" src="https://github.com/user-attachments/assets/803d7dbe-9a6a-4c24-90b0-7a02245a273a" />

---

## VBA Automation

VBA is used to automate repetitive tasks and enforce process discipline across the project.

Automation was applied to:
- Collect data from the entry form  
- Refresh all Pivot Tables and dashboard visuals  
- Export the dashboard as a PDF report  

This ensures the dashboard always reflects the most current data without manual intervention.

<img width="906" height="473" alt="Collect Data" src="https://github.com/user-attachments/assets/5472af71-2117-4e98-a9af-53a5e0f7a6bf" />

<img width="880" height="483" alt="VBA" src="https://github.com/user-attachments/assets/77cad249-c337-4452-9ad5-65c9683460ca" />


---

## Pivot Tables & Analysis Layer

Pivot Tables serve as the analytical engine of the project.

A deliberate decision was made **not to rely on Pivot Table filters for KPI calculations**. Instead, helper columns and explicit aggregations were used to maintain consistency and accuracy.

This design ensures:
- KPIs remain stable across all visuals  
- Slicers do not unintentionally distort metrics  
- The model scales safely as new data is added  

### Key Metrics Analyzed
- Total Employees  
- Active Employees  
- Workforce Distribution by Department  
- Workforce Distribution by Location  
- Workforce Distribution by Employment Type  
- Bonus Eligibility  
- Average Salary  
- Average Performance Rating  

---

## Dashboard Overview

The dashboard provides a **single-page, executive-level overview** of workforce performance and structure.

It is designed for clarity, speed, and decision-making rather than deep exploration.

### Dashboard Components
- KPI cards for high-level metrics  
- Workforce distribution charts  
- Performance rating distribution  
- Bonus eligibility breakdown  
- Interactive slicers  
- Refresh and export controls
  
<img width="1162" height="542" alt="Employee Performance   Workforce Overview" src="https://github.com/user-attachments/assets/9376dcd6-4246-4f12-a429-f87910967385" />

---

## Key Insights

Based on the dashboard analysis:

- The organization has **54 total employees**, with a smaller subset currently active  
- Employment types are evenly distributed across **Full-time, Part-time, and Contract** roles  
- Sales and IT departments have the highest workforce concentration  
- Only **26% of employees are bonus ineligible**, indicating strict incentive criteria  
- Performance ratings cluster around mid-to-high scores, suggesting consistent evaluation standards  
- Average salary varies significantly by department, reflecting role-based compensation differences  

These insights support evidence-based workforce planning and compensation decisions.

---

## Tools Used

- Microsoft Excel  
- Excel Tables  
- Pivot Tables  
- Pivot Charts  
- VBA (Visual Basic for Applications)  

---

## Project Summary

This project demonstrates an **end-to-end HR analytics and automation solution built entirely in Excel**.

By combining structured data design, controlled data entry, reliable analytical logic, and automation, the project mirrors how real-world HR analytics systems operate.

Beyond technical execution, the project highlights:
- Strong analytical thinking  
- Process-oriented design  
- Scalable dashboard development  
- Clear and effective storytelling with data  
