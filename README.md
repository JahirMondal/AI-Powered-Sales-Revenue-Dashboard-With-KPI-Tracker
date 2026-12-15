# 📊 AI-Powered Excel Automation & Sales Analytics Dashboard

### An Intelligent Excel-Based Analytics Solution Integrating Google Gemini AI, VBA Automation, and Interactive Data Visualization.

<p align="center">
  <img src="https://img.shields.io/badge/Microsoft%20Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white" />
  <img src="https://img.shields.io/badge/VBA-Automation-blue?style=for-the-badge" />
  <img src="https://img.shields.io/badge/Google-Gemini%20AI-8E75B2?style=for-the-badge&logo=googlegemini&logoColor=white" />
  <img src="https://img.shields.io/badge/API-REST-orange?style=for-the-badge" />
  <img src="https://img.shields.io/badge/Status-Developed-success?style=for-the-badge" />
</p>

---

## 📌 Overview

**AI-Powered Excel Automation & Sales Analytics Dashboard** is an advanced Microsoft Excel project that combines traditional data analytics, VBA automation, interactive dashboards, and Generative AI.

The project is designed to transform raw sales data into meaningful business insights while reducing repetitive manual operations.

It integrates **Google Gemini AI directly into an Excel-based workflow** through custom VBA programming and REST API communication.

Users can explore sales performance through interactive visualizations, filter business data using slicers, automate dashboard operations, and ask AI-powered questions about their sales dataset.

The project demonstrates how Microsoft Excel can be extended beyond traditional spreadsheet analysis into an intelligent, automated business analytics environment.

## 🖼️ Project Preview

### 📊 Interactive Sales Analytics Dashboard

![Dashboard Preview](dashboard.png)

### 🎯 Key Performance Indicators

![KPI Preview](kpi.png)

### ⚙️ VBA Macro Automation

![Macro Buttons](macros.png)

### 🎛️ Interactive Data Slicers

![Interactive Slicers](slicers.png)

### 📈 Sales Data Visualizations

![Charts](charts.png)

---

## ✨ Core Features

### 1. 📊 Interactive Sales Dashboard

A centralized dashboard designed to monitor business performance through visual analytics.

- Total Sales
- Total Profit
- Profit Margin
- Total Quantity
- Sales performance analysis
- Dynamic charts and visualizations

### 2. 🤖 Google Gemini AI Integration

Integrated Google Gemini AI into Microsoft Excel using VBA and REST API communication.

- AI-powered sales data analysis.
- Natural-language business questions.
- Automated sales summary generation.
- AI-generated business insights.
- Results displayed directly inside the Excel workbook.

Users can enter questions in the **AI Assistant** worksheet and execute them using the `ASK GEMINI` button.

### 3. ⚡ VBA Macro Automation

Developed custom VBA macros to automate repetitive dashboard operations.

- Dashboard refresh automation.
- Reset all slicer selections.
- AI Assistant button functionality.
- Automated sales summary preparation.
- API request and response handling.

### 4. 🎛️ Interactive Slicers

Implemented interactive Excel slicers for dynamic data filtering.

Available filters:

- Year
- Month
- Region

These filters allow users to explore sales performance across different time periods and geographical regions.

### 5. 📈 Advanced Data Visualization

The dashboard contains eight charts for different analytical perspectives, including:

- Sales by City
- Sales by Region
- Sales by Customer Segment
- Top 10 Products by Sales
- Sales Performance Trends
- Category-wise Sales Distribution
- Daily Sales Analysis
- Additional sales performance visualizations

### 6. 📋 Pivot Table-Based Analysis

Uses Excel PivotTables to organize and summarize sales information for dashboard reporting.

---

## 📂 Dataset Overview

The workbook contains a structured sales dataset with **500 sales records and 24 columns**.

| Data Category | Description |
|---|---|
| Order Information | Order ID, Order Date, Ship Date |
| Customer Information | Customer ID, Customer Name, Segment |
| Location Information | Country, City, State, Postal Code, Region |
| Product Information | Product ID, Category, Sub-Category, Product Name |
| Sales Metrics | Sales, Quantity, Discount, Profit |
| Time-Based Fields | Year, Month, Daily |

**Dataset Period:** January 2024 – December 2025

### 📊 Sample Dataset Performance

The included dataset produces the following overall figures:

| KPI | Value |
|---|---:|
| Total Sales | ₹371,843.47 |
| Total Profit | ₹47,909.31 |
| Profit Margin | 12.88% |
| Total Quantity | 1,713 |
| Total Records | 500 |

*These figures represent the workbook's included dataset and may change when the underlying data is updated.*

---

## 🏗️ Technical Architecture

The project follows an Excel-to-AI integration workflow using VBA and HTTP communication.

```text
       USER INPUT
           |
           v
  +----------------------+
  |   Microsoft Excel    |
  |                      |
  |  Sales Data / Query  |
  +----------+-----------+
             |
             v
  +----------------------+
  |    VBA Automation    |
  |                      |
  |  Data Processing     |
  |  Sales Summary       |
  |  API Communication   |
  +----------+-----------+
             |
             v
  +----------------------+
  |    Google Gemini     |
  |       AI API         |
  |                      |
  |  AI Data Analysis    |
  |  Insight Generation  |
  +----------+-----------+
             |
             v
  +----------------------+
  |   JSON Response      |
  |                      |
  |  Response Parsing    |
  +----------+-----------+
             |
             v
  +----------------------+
  |    Excel Output      |
  |                      |
  |  AI Assistant        |
  |  Dashboard Insights  |
  +----------------------+
```

### 🔍 Workflow Explanation

1. The user enters a business-related question in the AI Assistant worksheet.
2. VBA prepares a structured summary from the sales dataset.
3. The workbook sends the question and relevant sales summary to Google Gemini through an HTTP POST request.
4. Gemini processes the information and generates an analytical response.
5. VBA handles the API response and extracts the generated content.
6. The result is displayed inside the Excel AI Assistant interface.

---

## 🛠️ Technology Stack

| Technology | Purpose |
|---|---|
| Microsoft Excel | Data management and dashboard development |
| VBA | Macro automation and programming |
| Google Gemini AI | AI-powered data analysis |
| REST API | Communication with the AI service |
| JSON | API request and response handling |
| MSXML2.ServerXMLHTTP.6.0 | HTTP communication |
| PivotTables | Data summarization |
| Excel Charts | Data visualization |
| Excel Slicers | Interactive filtering |

---

## 📁 Workbook Structure

The Excel project is organized into five worksheets.

| Worksheet | Functionality |
|---|---|
| Dashboard | Interactive sales analytics dashboard |
| Pivot | PivotTables and supporting calculations |
| Sales Data | Raw sales records and calculated fields |
| CONFIG | Gemini API key and model configuration |
| AI Assistant | AI question input and generated responses |

The VBA project also contains three code modules for automation and AI-related functionality.

---

## 🚀 Installation & Setup

### Step 1: Download the Project

Clone the repository:

```bash
git clone YOUR_GITHUB_REPOSITORY_URL
```

Alternatively, download `Project.xlsm` directly from GitHub.

### Step 2: Open the Workbook

- Open `Project.xlsm` using Microsoft Excel Desktop on Windows.
- Review the file's source before enabling macros.
- Enable macros if you trust the workbook.

### Step 3: Configure Google Gemini API

1. Obtain your API key from Google AI Studio.
2. Open the `CONFIG` worksheet.
3. Enter your API key in cell `B2`.
4. Check the Gemini model configuration in cell `B3`.
5. Save the workbook.

**Note:** The shared GitHub version should contain a placeholder instead of a real API key.

### Step 4: Explore the Dashboard

Open the `Dashboard` worksheet to explore:

- Sales KPIs
- Interactive charts
- Year, Month and Region slicers
- Dashboard automation controls

### Step 5: Use the AI Assistant

1. Open the `AI Assistant` worksheet.
2. Enter your business question in cell `B3`.
3. Click the `ASK GEMINI` button.
4. Wait for the API response.
5. View the generated analysis in the response area.

---

## 🔐 Security & API Usage

**API Key Security**

- Never publish your personal API key on GitHub.
- Keep credentials private.
- Use a placeholder in the publicly shared workbook.
- Configure your own API key before using the AI functionality.
- If a key has already been exposed, revoke it and generate a replacement.

**API Usage Management**

- AI requests require an active internet connection.
- API usage may be subject to provider quotas and pricing.
- Avoid unnecessary repeated requests.
- Review API responses and usage before running large-scale analysis.

---

## 🎯 Project Objectives

- Integrate Generative AI into Microsoft Excel.
- Automate repetitive business analytics operations.
- Develop interactive and user-friendly dashboards.
- Implement VBA-based automation.
- Connect Excel with external AI services using REST APIs.
- Generate meaningful business insights from structured sales data.

---

## 🔮 Future Enhancements

- Support for multiple AI providers.
- Advanced AI-generated sales reports.
- Improved API error handling and response validation.
- API response caching.
- Automated report generation.
- Enhanced dashboard customization.
- Advanced sales forecasting and predictive analytics.

---

## 👨‍💻 Developer

**Jahir Mondal**

B.Sc. in Information Technology (Artificial Intelligence)

Interested in Artificial Intelligence, Machine Learning, Data Analytics, VBA Automation, and Generative AI.

---

## ⭐ Support the Project

If you find this project useful:

- ⭐ Star this repository.
- 🍴 Fork the project.
- 💡 Share suggestions and improvements.
- 🤝 Contribute to future enhancements.

---

<p align="center">
  <b>Built with ❤️ by Jahir Mondal</b>
  <br/>
  <i>Bringing Artificial Intelligence and Business Analytics Together.</i>
</p>
