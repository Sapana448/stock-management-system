# Stock Management System

A web-based Stock Management System built with Django and PostgreSQL to help businesses manage their products, inventory, purchases, sales, customers, suppliers, and payments from one place.

## Project Overview

Managing stock and business transactions manually can be time-consuming and difficult to track. This project provides a centralized web application where business owners can maintain their business records and monitor important information through a dashboard.

The system brings inventory management and financial tracking together in one application.

## Dashboard

The dashboard is the main overview page of the system. It displays important business information so users can understand their current stock and financial situation without checking every record individually.

### 1. Inventory Overview

The dashboard contains four inventory summary cards:

- **Total Products:** Displays the total number of active products registered in the system.
- **Total Sales:** Displays the total recorded sales amount.
- **Total Purchases:** Displays the total recorded purchase amount.
- **Low Stock Products:** Shows the number of products that need attention because their stock is low.

### 2. Financial Summary

The Financial Summary section contains four cards that help users monitor business payments and outstanding amounts.

- **Money Received:** Displays the payments received from customers.
- **Money Paid:** Displays the payments made to suppliers.
- **Customer Outstanding:** Shows the amount of money customers still owe the business.
- **Supplier Outstanding:** Shows the amount payable to suppliers.

These figures help business owners understand how much money has been received, how much has been paid, and what amounts are still outstanding.

### 3. Low Stock Alerts

The Low Stock Alerts section helps users identify products that may need to be restocked.

It displays a table containing:

- Product Name
- Available Stock
- Reorder Level
- Status

This helps users monitor product availability and avoid running out of important products.

## Main Features

### 1. Product Management

- Add new products.
- View product information.
- Edit and delete product records.
- Maintain product stock information.

### 2. Purchase Management

- Record purchases from suppliers.
- Manage purchase records.
- Maintain purchase-related information.

### 3. Sales Management

- Record sales to customers.
- Manage sales records.
- Maintain sales-related information.

### 4. Supplier Management

- Add and manage supplier information.
- Maintain supplier records.
- Connect suppliers with purchase transactions.

### 5. Customer Management

- Add and manage customer information.
- Maintain customer records.
- Connect customers with sales transactions.

### 6. Payment Management

The payment section provides two main areas:

**Customer Payments**
- Record payments received from customers.
- Manage customer payment records.
- Track payments related to sales invoices.

**Supplier Payments**
- Record payments made to suppliers.
- Manage supplier payment records.
- Track payments related to purchase invoices.

### 7. Payment Allocation

The system supports allocating customer and supplier payments to their related sales and purchase invoices. This helps maintain payment records and monitor outstanding amounts.

## How Does the System Work?

The application follows a simple workflow:

1. Users enter product, customer, and supplier information.
2. Users record purchases when products are purchased from suppliers.
3. Users record sales when products are sold to customers.
4. The system maintains stock information based on purchase and sales transactions.
5. Users record payments received from customers and payments made to suppliers.
6. Payments can be allocated to their respective invoices.
7. The dashboard retrieves the required information and displays inventory and financial summaries.

## Database and Data Storage

The system uses **PostgreSQL** as its database.

All important business records are stored in the database, including:

- Product information
- Customer information
- Supplier information
- Purchase records
- Sales records
- Customer payment records
- Supplier payment records
- Payment allocation records

### How Is Data Saved?

Django acts as the connection between the website and the PostgreSQL database.

When a user adds, edits, or deletes a record:

1. The user performs an action through the website.
2. Django processes the request.
3. Django communicates with PostgreSQL.
4. The database saves or updates the information.
5. The application retrieves the information whenever it is needed.

The dashboard also retrieves information from PostgreSQL to display updated business figures.

**Important:** The database and the project source code are separate. Uploading this project to GitHub does not upload the business records stored in PostgreSQL.

## Technologies Used

| Technology | Purpose |
|---|---|
| Python | Main programming language used to develop the application |
| Django | Backend framework used to manage application logic and database operations |
| HTML5 | Creates the structure of web pages |
| CSS3 | Controls the design and appearance of the website |
| Bootstrap | Helps create a clean and responsive user interface |
| JavaScript | Adds interactive functionality to web pages |
| PostgreSQL | Stores business and transaction records |
| Git and GitHub | Used for source code version control and project management |

## Project Structure

The project is organized into two main parts:

- **Django Web Application:** Handles the website, business modules, dashboard, and database operations.
- **Database:** PostgreSQL stores the business information and transaction records.

## Project Objective

The main objective of this project is to make inventory and business management easier for small businesses.

It aims to:

- Reduce manual record-keeping.
- Organize product and stock information.
- Simplify purchase and sales management.
- Maintain customer and supplier payment records.
- Help business owners monitor outstanding payments.
- Provide a clear overview of business activities through a dashboard.

## Future Improvements

Possible future improvements include:

- Advanced business reports.
- Profit and loss analysis.
- Data export to Excel and PDF.
- User roles and access permissions.
- Online deployment for access from anywhere.
- Automated database backup and recovery.

---

**Developed as a practical web-based Stock Management System project.**