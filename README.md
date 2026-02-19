# Coffee Shop Inventory Management System

An automated warehouse inventory system for a chain of three coffee shops in Kyiv. This system helps managers reduce the 1.5 hours spent on manual inventory and prevents milk shortages and baked goods spoilage.

## Features

- **Automated Inventory Processing**: Analyzes stock levels across three locations (Podil, Pechersk, Obolon)
- **Smart Notifications**: Generates Telegram alerts for critical shortages
- **Email Order Generation**: Creates automatic orders for critical items
- **Excel Reporting**: Color-coded reports (Red: Critical, Yellow: Low, Green: OK)
- **Type Safety**: Full type hinting for better code maintainability
- **Comprehensive Logging**: Detailed logs for tracking all operations

## Quick Start

1. **Install Dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

2. **Run the System**:
   ```bash
   python inventory_system.py
   ```

3. **Check Results**:
   - Console output shows processing status
   - `inventory_report.xlsx` generated with color highlighting
   - Critical items trigger Telegram and email notifications

## Inventory Logic

### Status Levels
- **🔴 CRITICAL**: Current stock < minimum stock
  - Generates Telegram alert
  - Creates automatic email order
  - Orders up to optimal stock level
  
- **🟡 LOW**: Current stock < 120% of minimum stock
  - Shows order recommendation
  - No automatic alerts
  
- **🟢 OK**: Current stock ≥ 120% of minimum stock
  - No action needed

### Sample Products
- **Whole Bean Coffee**: Min 5kg, Optimal 15kg
- **2.5% Milk**: Min 15L, Optimal 30L  
- **Croissants**: Min 10 pcs, Optimal 25 pcs

### Suppliers
- **Coffee Import**: Coffee beans supplier
- **BakeryPro**: Baked goods supplier
- **PackService**: Milk and beverages supplier

## File Structure

```
├── inventory_system.py    # Main processing script
├── requirements.txt       # Python dependencies
├── inventory_report.xlsx  # Generated Excel report
└── README.md             # This documentation
```

## Output Examples

### Telegram Alert Message
```
🚨 CRITICAL INVENTORY ALERT 🚨

📍 Location: Podil
☕ Product: Whole Bean Coffee
📊 Current Stock: 3.2 kg
📉 Minimum Required: 5.0 kg
⚠️ Shortage: 1.8 kg

📞 Supplier: Coffee Import
📧 Contact: orders@coffeeimport.ua
📱 Phone: +380 44 123 4567

🛒 Recommended Order: 11.8 kg

Please contact supplier immediately!
```

### Email Order Subject
```
Automatic Order #2026-02-19-001
```

## System Architecture

The system uses a modular design with clear separation of concerns:

1. **Data Models**: `ProductInfo` and `InventoryStatus` dataclasses
2. **Core Logic**: `InventoryProcessor` class with methods for:
   - Status checking
   - Message generation
   - Excel export
   - Full workflow orchestration

## Benefits

- **Time Savings**: Reduces manual inventory time from 1.5 hours to minutes
- **Prevents Shortages**: Automatic alerts for critical items
- **Reduces Waste**: Better inventory planning prevents spoilage
- **Easy to Understand**: Human-readable code with clear logging
- **Scalable**: Modular design allows easy expansion

## Technical Requirements

- Python 3.8+
- pandas >= 2.0.0
- openpyxl >= 3.1.0

## Usage Tips

1. Run the system daily for best results
2. Check the Excel report for overall inventory health
3. Act on critical alerts immediately
4. Customize inventory thresholds as needed
5. Add new products by updating the sample data structure

## Future Enhancements

- Real-time inventory integration
- Database storage for historical data
- Web dashboard for managers
- SMS notifications integration
- Supplier API integration for automatic ordering
