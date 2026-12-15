# 📊 AI-Powered Excel Automation & Analytics Workbook

### Transforming Microsoft Excel into an AI-Powered Data Analytics Platform

<p align="center">
  <img src="https://img.shields.io/badge/Platform-Microsoft%20Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white" />
  <img src="https://img.shields.io/badge/Language-VBA-blue?style=for-the-badge" />
  <img src="https://img.shields.io/badge/AI-Gemini%20API-8E75B2?style=for-the-badge" />
  <img src="https://img.shields.io/badge/Integration-REST%20API-orange?style=for-the-badge" />
  <img src="https://img.shields.io/badge/Status-Completed-success?style=for-the-badge" />
</p>

---

## 🖼️ Project Showcase

### 📊 Interactive Analytics Dashboard
![Dashboard Preview](dashboard.png)

### 🎯 Key Performance Indicators (KPIs)
![KPI Preview](kpi.png)

### ⚙️ Macro Buttons & Automation
![Macro Buttons](macros.png)

### 🎛️ Interactive Data Slicers
![Slicers](slicers.png)

### 📈 Dynamic Charts & Visualizations
![Charts](charts.png)

---

## 📌 Executive Summary

The **AI-Powered Excel Automation & Analytics Workbook** is designed to eliminate repetitive data processing tasks by integrating Large Language Model (LLM) capabilities directly into Microsoft Excel.

Data analysts often spend significant time cleaning unstructured data, categorizing text, summarizing feedback, and generating insights using external tools.

This project bridges that gap through a macro-enabled Excel workbook (`Project.xlsm`) that connects Microsoft Excel with an external AI API.

By developing custom VBA User-Defined Functions (UDFs), the workbook allows users to execute AI-powered operations directly from Excel cells using familiar worksheet formulas.

**The result:** An intelligent spreadsheet environment that combines traditional Excel analytics, AI-powered text processing, interactive dashboards, and VBA automation in a single workbook.

---

## ✨ Key Features

| Feature | Description |
|---|---|
| 🤖 AI Integration | Connects Excel with the Gemini API for AI-powered processing. |
| 🧠 Custom AI Formulas | Executes AI prompts directly through custom VBA worksheet functions. |
| ⚡ Automated Processing | Processes and categorizes multiple rows of unstructured text. |
| 📊 Interactive Dashboard | Displays important business metrics through dynamic visualizations. |
| 🎛️ Interactive Slicers | Filters dashboard data based on selected criteria. |
| 📈 Dynamic Charts | Presents analytical insights using Excel charts. |
| 🔄 Macro Automation | Uses VBA macros for dashboard actions and repetitive tasks. |
| 🔐 API Configuration | Provides a dedicated configuration sheet for API credentials. |

---

## 🏗️ Technical Architecture

The project follows a direct communication architecture between Microsoft Excel and an external AI service.

```text
+-----------------------+
|     Microsoft Excel   |
|                       |
|  Raw Data + AI UDFs   |
+-----------+-----------+
            |
            v
+-----------------------+
|     Custom VBA        |
|                       |
| HTTP POST Requests    |
| JSON Parsing          |
| Response Handling     |
+-----------+-----------+
            |
            v
+-----------------------+
|     External AI API   |
|                       |
|   Gemini API          |
|   AI Processing       |
+-----------+-----------+
            |
            v
+-----------------------+
|    JSON Response      |
|                       |
| AI-Generated Results  |
+-----------+-----------+
            |
            v
+-----------------------+
|    Excel Workbook     |
|                       |
| Processed Data        |
| Dashboard Insights    |
+-----------------------+
```

### 🔍 How It Works

1. Users enter raw data or AI prompts into Excel.
2. Custom VBA functions receive the worksheet inputs.
3. VBA sends HTTP POST requests to the configured AI API.
4. The API processes the prompt and returns a JSON response.
5. VBA parses the response and extracts the generated content.
6. Excel displays the results directly in worksheet cells.
7. The dashboard presents the processed data through KPIs, slicers, and charts.

---

## 💡 Technical Highlights

**1. Native Excel Formula Integration**

Developed custom VBA User-Defined Functions (UDFs) to execute AI API requests directly within Excel cells, allowing AI operations alongside standard formulas such as `IF`, `VLOOKUP`, and `INDEX/MATCH`.

**2. Automated Batch Processing**

Utilized Excel's calculation engine to process, clean, enrich, and categorize unstructured text across multiple rows without requiring external Python scripts or CSV exports.

**3. Direct REST API Communication**

Implemented HTTP POST requests using the native Windows `MSXML2.XMLHTTP` library to communicate with external AI services.

**4. JSON Response Parsing**

Integrated custom JSON parsing to extract AI-generated responses and return structured results to Excel.

**5. Interactive Dashboard Automation**

Developed VBA macros, interactive slicers, KPI indicators, and dynamic charts to improve data exploration and reporting.

**6. Minimal External Dependencies**

Built primarily with native Excel VBA and Windows COM/HTTP libraries, avoiding the need for a separate Python runtime, external server, or third-party Excel add-ins.

---

## 🛠️ Technology Stack

| Category | Technologies |
|---|---|
| Spreadsheet Platform | Microsoft Excel |
| Programming Language | VBA (Visual Basic for Applications) |
| AI Integration | Google Gemini API |
| Communication | REST API, HTTP POST |
| Data Format | JSON |
| HTTP Library | MSXML2.XMLHTTP |
| Automation | Excel Macros & UDFs |
| Visualization | Excel Dashboard, KPIs, Charts & Slicers |

### 📋 Prerequisites

- Windows Operating System
- Microsoft Excel Desktop
- Macro execution enabled
- Active API key from a supported AI provider
- Internet connection for API communication

---

## 📁 Repository Structure

```text
AI-Powered-Excel-Automation/
│
├── 📄 Project.xlsm
│   └── Main macro-enabled Excel workbook
│
├── 📄 Module1.bas
│   └── VBA source code
│       ├── Custom AI Functions
│       ├── HTTP POST Requests
│       └── JSON Response Parsing
│
├── 🖼️ dashboard.png
│   └── Main dashboard preview
│
├── 🖼️ kpi.png
│   └── KPI indicators preview
│
├── 🖼️ macros.png
│   └── Macro buttons preview
│
├── 🖼️ slicers.png
│   └── Interactive slicers preview
│
├── 🖼️ charts.png
│   └── Charts and visualizations preview
│
└── 📄 README.md
    └── Project documentation
```

---

## 🚀 Installation & Setup Guide

Follow these steps to run the project on your computer.

### Step 1: Download the Repository

Clone the repository or download it as a ZIP file.

```bash
git clone YOUR_GITHUB_REPOSITORY_URL
```

Alternatively, download `Project.xlsm` directly from the repository.

### Step 2: Unblock the Excel File

1. Right-click `Project.xlsm`.
2. Select **Properties**.
3. Under the General tab, locate the Security section.
4. Check **Unblock**, if available.
5. Click Apply and OK.

Only unblock files from sources you trust.

### Step 3: Enable Macros

1. Open `Project.xlsm` using Microsoft Excel Desktop.
2. Review the file's source and security warnings.
3. Enable macros/content if you trust the workbook and its VBA code.

### Step 4: Configure Your API Key

1. Open the `CONFIG` worksheet.
2. Navigate to cell `B2`.
3. Replace `YOUR_API_KEY_HERE` with your own Gemini API key.
4. Save the workbook.

**Important:** Never share or upload a workbook containing your active API key.

### Step 5: Run the AI Assistant

1. Navigate to the `AI Assistant` worksheet.
2. Enter your question or prompt in cell `B3`.
3. Click the **ASK GEMINI** button.
4. Wait for the API response.
5. View the AI-generated result directly in Excel.

---

## 🔒 Security & Cost Management

**API Key Protection**

- Keep your actual API key private.
- Never commit a workbook containing a live API key to GitHub.
- Replace the API key with `YOUR_API_KEY_HERE` before sharing the workbook.
- Review VBA source code and workbook configuration before distributing the project.

**API Usage Optimization**

AI API requests may consume usage quota or incur costs depending on the provider and your account.

To avoid unnecessary repeated requests:

1. Complete the required AI processing.
2. Copy the generated results.
3. Use **Paste Special → Values** to preserve the outputs.
4. Avoid unnecessary recalculation of AI-powered formulas.

---

## 🎯 Project Objectives

- Integrate Generative AI into traditional spreadsheet workflows.
- Reduce repetitive manual data-processing tasks.
- Automate text classification and summarization.
- Build interactive and dynamic Excel dashboards.
- Demonstrate practical VBA and REST API integration.
- Improve analytical efficiency through AI-assisted automation.

---

## 🔮 Future Improvements

- Support for additional AI providers.
- Advanced error handling and API response validation.
- API request caching to reduce repeated calls.
- Improved batch processing and performance optimization.
- More advanced dashboard visualizations.
- Enhanced API credential management.

---

## 👨‍💻 Developer

**Jahir Mondal**

B.Sc. in Information Technology (Artificial Intelligence)

Interested in Artificial Intelligence, Machine Learning, Data Analytics, and Automation.

---

## ⭐ Support

If you find this project useful or interesting:

- Give this repository a ⭐ Star.
- Fork the repository.
- Explore the VBA implementation.
- Share your feedback and suggestions.

**Built with ❤️ using Microsoft Excel, VBA, and Generative AI.**
