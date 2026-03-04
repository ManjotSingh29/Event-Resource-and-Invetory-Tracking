=========================================================
BREAKFAST AND LUNCH PROGRAM INVENTORY TRACKER
=========================================================

DESCRIPTION
---------------------------------------------------------
This is a desktop-based Inventory Tracker built with Python
(Tkinter GUI + SQLite database) for tracking food events
and other resources.

Features
- Create and manage multiple events (Breakfast  Lunch)
- Add custom resource categories (Speakers, Equipment, Food)
- Add inventory per event
- View dashboard statistics
- Detect low stock items (≤5)
- Export all data to Excel
- Persistent SQLite database

---------------------------------------------------------
INSTALLATION
---------------------------------------------------------

1. Install Python 3.10 or newer.

2. Install required package

   pip install openpyxl

3. Run the program

   python Breakfast and Lunch Program Inventory Tracker.py

---------------------------------------------------------
DATABASE
---------------------------------------------------------

Database file Breakfast_Lunch_Inventory.db

Tables
- events
- categories
- inventory

---------------------------------------------------------
LOW STOCK ALERT
---------------------------------------------------------

Any inventory item with quantity = 5 will
appear in red on the Dashboard.

---------------------------------------------------------
EXCEL EXPORT
---------------------------------------------------------

Click Export All Data to Excel

Generates Breakfast_and_Lunch_Inventory.xlsx

---------------------------------------------------------
FOLDER STRUCTURE
---------------------------------------------------------

Breakfast_and_Lunch_Program
│
├── Breakfast and Lunch Program Inventory Tracker.py
├── README.txt
├── Breakfast_Lunch_Inventory.db
└── Breakfast_and_Lunch_Inventory.xlsx


=========================================================