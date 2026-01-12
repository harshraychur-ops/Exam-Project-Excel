# 📊 Excel Sales Data Analysis Project

## 📌 Project Overview
This project focuses on analyzing sales data using **Microsoft Excel** to extract meaningful business insights.  
The dataset includes information related to **products, customers, orders, sales amount, quantity, payment methods, and purchase dates**.

The analysis uses **Excel formulas, functions, pivot tables, and charts** to identify sales trends and top-performing products.

---

## 📁 Dataset Description
The Excel file contains the following key columns:

- Order ID  
- Product Name  
- Product Category  
- Quantity  
- Unit Price  
- Total Sales  
- Purchase Date  
- Customer Name  
- Region  
- Payment Method  

---

## 🎯 Objectives
- Identify the **top-selling product**
- Calculate **total and average sales**
- Analyze **monthly sales trends**
- Understand **payment method distribution**
- Create a **sales performance dashboard**

---

## 🛠️ Tools & Techniques Used
- Microsoft Excel  
- INDEX & MATCH Functions  
- Pivot Tables  
- Conditional Formatting  
- Charts & Visualizations  

---

## 📌 Key Excel Functions Used

### 🔹 INDEX & MATCH
Used to find sales values dynamically based on product or customer.

**Example:**
```excel
=INDEX(Sales_Amount, MATCH(Max_Sales, Sales_Amount, 0))
