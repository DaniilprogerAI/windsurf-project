#!/usr/bin/env python3
"""
Coffee Shop Inventory Management System
Automated warehouse inventory system for three coffee shops in Kyiv.

Author: Inventory Management System
Date: 2026-02-19
"""

from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple
from enum import Enum
import pandas as pd
from datetime import datetime
import openpyxl
from openpyxl.styles import PatternFill, Font
from openpyxl.utils.dataframe import dataframe_to_rows


class InventoryStatus(Enum):
    """Inventory status enumeration"""
    CRITICAL = "CRITICAL"
    LOW = "LOW"
    OK = "OK"


@dataclass
class ProductInfo:
    """Product information structure"""
    name: str
    current_stock: float
    min_stock: float
    optimal_stock: float
    unit: str
    supplier: str
    supplier_contact: str = ""


@dataclass
class LocationInventory:
    """Location inventory structure"""
    name: str
    products: Dict[str, ProductInfo]


@dataclass
class InventoryAlert:
    """Inventory alert structure"""
    location: str
    product: str
    status: InventoryStatus
    current_stock: float
    min_stock: float
    shortage_amount: float
    order_recommendation: float


class InventoryManager:
    """Main inventory management class"""
    
    def __init__(self):
        """Initialize inventory manager with sample data"""
        self.locations: Dict[str, LocationInventory] = {}
        self.alerts: List[InventoryAlert] = []
        self._initialize_sample_data()
    
    def _initialize_sample_data(self) -> None:
        """Initialize sample inventory data for three coffee shops"""
        
        # Sample data for three locations
        sample_data = {
            "Podil": {
                "Whole Bean Coffee": ProductInfo(
                    name="Whole Bean Coffee",
                    current_stock=3.2,
                    min_stock=5.0,
                    optimal_stock=15.0,
                    unit="kg",
                    supplier="Coffee Import",
                    supplier_contact="tel:+380501234567"
                ),
                "2.5% Milk": ProductInfo(
                    name="2.5% Milk",
                    current_stock=8.5,
                    min_stock=15.0,
                    optimal_stock=30.0,
                    unit="l",
                    supplier="PackService",
                    supplier_contact="tel:+380501234568"
                ),
                "Croissants": ProductInfo(
                    name="Croissants",
                    current_stock=5,
                    min_stock=10,
                    optimal_stock=25,
                    unit="pcs",
                    supplier="BakeryPro",
                    supplier_contact="tel:+380501234569"
                )
            },
            "Pechersk": {
                "Whole Bean Coffee": ProductInfo(
                    name="Whole Bean Coffee",
                    current_stock=6.8,
                    min_stock=5.0,
                    optimal_stock=15.0,
                    unit="kg",
                    supplier="Coffee Import",
                    supplier_contact="tel:+380501234567"
                ),
                "2.5% Milk": ProductInfo(
                    name="2.5% Milk",
                    current_stock=14.2,
                    min_stock=15.0,
                    optimal_stock=30.0,
                    unit="l",
                    supplier="PackService",
                    supplier_contact="tel:+380501234568"
                ),
                "Croissants": ProductInfo(
                    name="Croissants",
                    current_stock=12,
                    min_stock=10,
                    optimal_stock=25,
                    unit="pcs",
                    supplier="BakeryPro",
                    supplier_contact="tel:+380501234569"
                )
            },
            "Obolon": {
                "Whole Bean Coffee": ProductInfo(
                    name="Whole Bean Coffee",
                    current_stock=4.1,
                    min_stock=5.0,
                    optimal_stock=15.0,
                    unit="kg",
                    supplier="Coffee Import",
                    supplier_contact="tel:+380501234567"
                ),
                "2.5% Milk": ProductInfo(
                    name="2.5% Milk",
                    current_stock=25.0,
                    min_stock=15.0,
                    optimal_stock=30.0,
                    unit="l",
                    supplier="PackService",
                    supplier_contact="tel:+380501234568"
                ),
                "Croissants": ProductInfo(
                    name="Croissants",
                    current_stock=8,
                    min_stock=10,
                    optimal_stock=25,
                    unit="pcs",
                    supplier="BakeryPro",
                    supplier_contact="tel:+380501234569"
                )
            }
        }
        
        for location_name, products in sample_data.items():
            self.locations[location_name] = LocationInventory(
                name=location_name,
                products=products
            )
    
    def check_inventory_status(self, product: ProductInfo) -> InventoryStatus:
        """
        Check inventory status for a product
        
        Args:
            product: Product information
            
        Returns:
            InventoryStatus: CRITICAL, LOW, or OK
        """
        if product.current_stock < product.min_stock:
            return InventoryStatus.CRITICAL
        elif product.current_stock < (product.min_stock * 1.2):
            return InventoryStatus.LOW
        else:
            return InventoryStatus.OK
    
    def generate_alerts(self) -> List[InventoryAlert]:
        """
        Generate inventory alerts for all locations and products
        
        Returns:
            List of InventoryAlert objects
        """
        self.alerts = []
        
        for location_name, location in self.locations.items():
            for product_name, product in location.products.items():
                status = self.check_inventory_status(product)
                
                if status != InventoryStatus.OK:
                    shortage = max(0, product.min_stock - product.current_stock)
                    order_recommendation = product.optimal_stock - product.current_stock
                    
                    alert = InventoryAlert(
                        location=location_name,
                        product=product_name,
                        status=status,
                        current_stock=product.current_stock,
                        min_stock=product.min_stock,
                        shortage_amount=shortage,
                        order_recommendation=order_recommendation
                    )
                    self.alerts.append(alert)
        
        return self.alerts
    
    def generate_telegram_message(self, alert: InventoryAlert) -> str:
        """
        Generate Telegram message for critical inventory alert
        
        Args:
            alert: Inventory alert
            
        Returns:
            Formatted Telegram message
        """
        location = self.locations[alert.location]
        product = location.products[alert.product]
        
        message = f"""🚨 CRITICAL INVENTORY ALERT 🚨

📍 Location: {alert.location}
☕ Product: {alert.product}
📊 Current Stock: {alert.current_stock} {product.unit}
⚠️ Minimum Required: {alert.min_stock} {product.unit}
📉 Shortage: {alert.shortage_amount} {product.unit}

📞 Supplier: {product.supplier}
📱 Contact: {product.supplier_contact}

⏰ Immediate action required! Please place order to avoid stockout."""
        
        return message
    
    def generate_email_order(self, alert: InventoryAlert) -> Tuple[str, str]:
        """
        Generate email order for critical inventory items
        
        Args:
            alert: Inventory alert
            
        Returns:
            Tuple of (subject, body) for email
        """
        location = self.locations[alert.location]
        product = location.products[alert.product]
        
        # Generate order number
        date_str = datetime.now().strftime("%Y-%m-%d")
        order_number = f"Automatic Order #{date_str}-001"
        
        # Calculate order quantity (up to optimal stock)
        order_quantity = min(
            alert.order_recommendation,
            product.optimal_stock - product.current_stock
        )
        
        subject = order_number
        
        body = f"""Dear {product.supplier} Team,

This is an automatic order generated from our inventory management system.

ORDER DETAILS:
Order Number: {order_number}
Date: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
Location: {alert.location}

PRODUCT:
- Product Name: {product.name}
- Order Quantity: {order_quantity:.1f} {product.unit}
- Current Stock: {product.current_stock} {product.unit}
- Optimal Stock: {product.optimal_stock} {product.unit}

DELIVERY INFORMATION:
- Delivery Address: {alert.location} Coffee Shop, Kyiv
- Urgency: CRITICAL - Immediate delivery required
- Contact: {product.supplier_contact}

This order was automatically generated due to critical inventory levels.
Please confirm receipt and provide estimated delivery time.

Best regards,
Inventory Management System
Coffee Chain Kyiv"""

        return subject, body
    
    def create_inventory_report(self, filename: str = "inventory_report.xlsx") -> None:
        """
        Create Excel inventory report with color highlighting
        
        Args:
            filename: Output Excel filename
        """
        # Prepare data for DataFrame
        data = []
        for location_name, location in self.locations.items():
            for product_name, product in location.products.items():
                status = self.check_inventory_status(product)
                
                data.append({
                    "Location": location_name,
                    "Product": product_name,
                    "Current Stock": f"{product.current_stock} {product.unit}",
                    "Min Stock": f"{product.min_stock} {product.unit}",
                    "Optimal Stock": f"{product.optimal_stock} {product.unit}",
                    "Status": status.value,
                    "Supplier": product.supplier,
                    "Supplier Contact": product.supplier_contact
                })
        
        # Create DataFrame
        df = pd.DataFrame(data)
        
        # Create Excel workbook
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Inventory Report"
        
        # Write DataFrame to worksheet
        for r in dataframe_to_rows(df, index=False, header=True):
            ws.append(r)
        
        # Define colors
        red_fill = PatternFill(start_color="FF6B6B", end_color="FF6B6B", fill_type="solid")
        yellow_fill = PatternFill(start_color="FFD93D", end_color="FFD93D", fill_type="solid")
        green_fill = PatternFill(start_color="6BCF7F", end_color="6BCF7F", fill_type="solid")
        
        # Apply color formatting based on status
        for row in range(2, ws.max_row + 1):  # Skip header row
            status_cell = ws.cell(row=row, column=6)  # Status column
            
            if status_cell.value == "CRITICAL":
                for col in range(1, ws.max_column + 1):
                    ws.cell(row=row, column=col).fill = red_fill
                    ws.cell(row=row, column=col).font = Font(color="FFFFFF", bold=True)
            elif status_cell.value == "LOW":
                for col in range(1, ws.max_column + 1):
                    ws.cell(row=row, column=col).fill = yellow_fill
                    ws.cell(row=row, column=col).font = Font(bold=True)
            elif status_cell.value == "OK":
                for col in range(1, ws.max_column + 1):
                    ws.cell(row=row, column=col).fill = green_fill
        
        # Adjust column widths
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 20)
            ws.column_dimensions[column_letter].width = adjusted_width
        
        # Save workbook
        wb.save(filename)
        print(f"✅ Inventory report saved to {filename}")
    
    def process_inventory(self) -> None:
        """
        Main processing function - checks inventory and generates alerts/orders
        """
        print("🔍 Starting inventory analysis...")
        print("=" * 50)
        
        # Generate alerts
        alerts = self.generate_alerts()
        
        if not alerts:
            print("✅ All inventory levels are optimal!")
            return
        
        print(f"📊 Found {len(alerts)} items requiring attention:")
        print()
        
        # Process each alert
        for alert in alerts:
            location = self.locations[alert.location]
            product = location.products[alert.product]
            
            print(f"📍 {alert.location} - {alert.product}")
            print(f"   Status: {alert.status.value}")
            print(f"   Current: {alert.current_stock} {product.unit} | Minimum: {alert.min_stock} {product.unit}")
            
            if alert.status == InventoryStatus.CRITICAL:
                # Generate Telegram message
                telegram_msg = self.generate_telegram_message(alert)
                print(f"   📱 Telegram alert generated")
                
                # Generate email order
                subject, body = self.generate_email_order(alert)
                print(f"   📧 Email order generated: {subject}")
                print(f"   📦 Order quantity: {alert.order_recommendation:.1f} {product.unit}")
                
            elif alert.status == InventoryStatus.LOW:
                print(f"   ⚠️ Recommendation: Order {alert.order_recommendation:.1f} {product.unit} soon")
            
            print()
        
        # Create Excel report
        self.create_inventory_report()
        
        print("=" * 50)
        print("✅ Inventory processing complete!")
        print(f"📊 Critical items: {len([a for a in alerts if a.status == InventoryStatus.CRITICAL])}")
        print(f"⚠️ Low stock items: {len([a for a in alerts if a.status == InventoryStatus.LOW])}")


def main():
    """Main function to run the inventory management system"""
    print("☕ Coffee Shop Inventory Management System")
    print("=" * 50)
    
    # Initialize inventory manager
    manager = InventoryManager()
    
    # Process inventory
    manager.process_inventory()


if __name__ == "__main__":
    main()
