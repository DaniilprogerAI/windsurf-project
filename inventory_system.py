#!/usr/bin/env python3
"""
Automated Warehouse Inventory System for Coffee Shops
=====================================================

This script processes inventory data and automates inventory management for three coffee shops in Kyiv.
It handles notifications, order generation, and Excel reporting with color highlighting.

Author: Inventory Management System
Version: 1.0.0
"""

from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple
from datetime import datetime
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill
from openpyxl.utils.dataframe import dataframe_to_rows
import logging

# Configure logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# Define color constants for Excel highlighting
COLOR_CRITICAL = "FFFF0000"  # Red
COLOR_LOW = "FFFFFF00"      # Yellow  
COLOR_OK = "FF00FF00"       # Green

@dataclass
class ProductInfo:
    """Stores product information and inventory parameters"""
    current_stock: float
    min_stock: float
    optimal_stock: float
    unit: str
    supplier: str
    
    def __post_init__(self):
        """Validate product data after initialization"""
        if self.min_stock <= 0:
            raise ValueError("min_stock must be positive")
        if self.optimal_stock <= self.min_stock:
            raise ValueError("optimal_stock must be greater than min_stock")

@dataclass
class InventoryStatus:
    """Represents the status of a product's inventory"""
    status: str  # "CRITICAL", "LOW", "OK"
    shortage_amount: float
    order_recommendation: float
    
class InventoryProcessor:
    """Main class for processing inventory data and generating reports"""
    
    def __init__(self):
        """Initialize the inventory processor with sample data"""
        self.inventory_data = self._initialize_sample_data()
        self.suppliers = {
            "Coffee Import": {
                "contact": "+380 44 123 4567",
                "email": "orders@coffeeimport.ua"
            },
            "BakeryPro": {
                "contact": "+380 44 234 5678", 
                "email": "supply@bakerypro.ua"
            },
            "PackService": {
                "contact": "+380 44 345 6789",
                "email": "delivery@packservice.ua"
            }
        }
    
    def _initialize_sample_data(self) -> Dict[str, Dict[str, ProductInfo]]:
        """Initialize inventory data - UPDATE WITH REAL DATA"""
        return {
            "Podil": {
                "Whole Bean Coffee": ProductInfo(
                    current_stock=3.2,  # TODO: Update with real stock
                    min_stock=5.0,
                    optimal_stock=15.0,
                    unit="kg",
                    supplier="Coffee Import"
                ),
                "2.5% Milk": ProductInfo(
                    current_stock=8.5,
                    min_stock=15.0,
                    optimal_stock=30.0,
                    unit="L",
                    supplier="PackService"
                ),
                "Croissants": ProductInfo(
                    current_stock=5,
                    min_stock=10,
                    optimal_stock=25,
                    unit="pcs",
                    supplier="BakeryPro"
                )
            },
            "Pechersk": {
                "Whole Bean Coffee": ProductInfo(
                    current_stock=12.5,
                    min_stock=5.0,
                    optimal_stock=15.0,
                    unit="kg",
                    supplier="Coffee Import"
                ),
                "2.5% Milk": ProductInfo(
                    current_stock=14.0,
                    min_stock=15.0,
                    optimal_stock=30.0,
                    unit="L",
                    supplier="PackService"
                ),
                "Croissants": ProductInfo(
                    current_stock=8,
                    min_stock=10,
                    optimal_stock=25,
                    unit="pcs",
                    supplier="BakeryPro"
                )
            },
            "Obolon": {
                "Whole Bean Coffee": ProductInfo(
                    current_stock=4.8,
                    min_stock=5.0,
                    optimal_stock=15.0,
                    unit="kg",
                    supplier="Coffee Import"
                ),
                "2.5% Milk": ProductInfo(
                    current_stock=25.0,
                    min_stock=15.0,
                    optimal_stock=30.0,
                    unit="L",
                    supplier="PackService"
                ),
                "Croissants": ProductInfo(
                    current_stock=15,
                    min_stock=10,
                    optimal_stock=25,
                    unit="pcs",
                    supplier="BakeryPro"
                )
            }
        }
    
    def check_inventory_status(self, product: ProductInfo) -> InventoryStatus:
        """
        Check the inventory status of a product
        
        Args:
            product: ProductInfo object containing inventory data
            
        Returns:
            InventoryStatus object with status and recommendations
        """
        current = product.current_stock
        minimum = product.min_stock
        optimal = product.optimal_stock
        
        if current < minimum:
            # CRITICAL status
            shortage = minimum - current
            order_amount = optimal - current
            return InventoryStatus(
                status="CRITICAL",
                shortage_amount=shortage,
                order_recommendation=order_amount
            )
        elif current < (minimum * 1.2):
            # LOW status (less than 120% of minimum)
            shortage = 0
            order_amount = optimal - current
            return InventoryStatus(
                status="LOW",
                shortage_amount=shortage,
                order_recommendation=order_amount
            )
        else:
            # OK status
            return InventoryStatus(
                status="OK",
                shortage_amount=0,
                order_recommendation=0
            )
    
    def generate_telegram_message(self, location: str, product_name: str, 
                                product: ProductInfo, status: InventoryStatus) -> str:
        """
        Generate Telegram message for critical inventory shortages
        
        Args:
            location: Coffee shop location
            product_name: Name of the product
            product: ProductInfo object
            status: InventoryStatus object
            
        Returns:
            Formatted Telegram message
        """
        if status.status != "CRITICAL":
            return ""
        
        supplier_info = self.suppliers.get(product.supplier, {})
        
        message = f"""🚨 CRITICAL INVENTORY ALERT 🚨

📍 Location: {location}
☕ Product: {product_name}
📊 Current Stock: {product.current_stock} {product.unit}
📉 Minimum Required: {product.min_stock} {product.unit}
⚠️ Shortage: {status.shortage_amount:.1f} {product.unit}

📞 Supplier: {product.supplier}
📧 Contact: {supplier_info.get('email', 'N/A')}
📱 Phone: {supplier_info.get('contact', 'N/A')}

🛒 Recommended Order: {status.order_recommendation:.1f} {product.unit}

Please contact supplier immediately!"""
        
        return message
    
    def generate_email_order(self, location: str, product_name: str,
                           product: ProductInfo, status: InventoryStatus) -> Tuple[str, str]:
        """
        Generate email order for critical inventory products
        
        Args:
            location: Coffee shop location
            product_name: Name of the product
            product: ProductInfo object
            status: InventoryStatus object
            
        Returns:
            Tuple of (subject, body) for the email
        """
        if status.status != "CRITICAL":
            return "", ""
        
        # Generate order number with date and sequence
        date_str = datetime.now().strftime("%Y-%m-%d")
        order_number = f"Automatic Order #{date_str}-001"
        
        supplier_info = self.suppliers.get(product.supplier, {})
        
        subject = order_number
        body = f"""Dear {product.supplier} Team,

We would like to place an automatic order for the following item:

Order Details:
=============
Order Number: {order_number}
Date: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
Location: {location}

Product Information:
==================
Product: {product_name}
Quantity: {status.order_recommendation:.1f} {product.unit}
Current Stock: {product.current_stock} {product.unit}
Minimum Required: {product.min_stock} {product.unit}

This is an automatic order generated due to critical inventory levels.
Please confirm delivery date and total cost.

Best regards,
Inventory Management System
Coffee Shops Chain
Kyiv

Contact Information:
Email: inventory@coffeeshops.ua
Phone: +380 44 000 0000"""
        
        return subject, body
    
    def process_all_inventory(self) -> List[Dict]:
        """
        Process all inventory data and return results for reporting
        
        Returns:
            List of dictionaries containing processed inventory data
        """
        results = []
        
        for location, products in self.inventory_data.items():
            for product_name, product_info in products.items():
                status = self.check_inventory_status(product_info)
                
                result = {
                    "Location": location,
                    "Product": product_name,
                    "Current Stock": product_info.current_stock,
                    "Unit": product_info.unit,
                    "Min Stock": product_info.min_stock,
                    "Optimal Stock": product_info.optimal_stock,
                    "Status": status.status,
                    "Shortage Amount": status.shortage_amount,
                    "Order Recommendation": status.order_recommendation,
                    "Supplier": product_info.supplier
                }
                
                results.append(result)
                
                # Generate notifications for critical items
                if status.status == "CRITICAL":
                    telegram_msg = self.generate_telegram_message(
                        location, product_name, product_info, status
                    )
                    email_subject, email_body = self.generate_email_order(
                        location, product_name, product_info, status
                    )
                    
                    logger.info(f"🚨 CRITICAL - {location} - {product_name}")
                    logger.info(f"Telegram message generated for {product_name}")
                    logger.info(f"Email order generated: {email_subject}")
                    
                    # Store notifications in result for potential use
                    result["telegram_message"] = telegram_msg
                    result["email_subject"] = email_subject
                    result["email_body"] = email_body
                
                elif status.status == "LOW":
                    logger.info(f"⚠️ LOW STOCK - {location} - {product_name}")
                    logger.info(f"Order recommendation: {status.order_recommendation:.1f} {product_info.unit}")
        
        return results
    
    def export_to_excel(self, data: List[Dict], filename: str = "inventory_report.xlsx"):
        """
        Export inventory data to Excel with color highlighting
        
        Args:
            data: List of dictionaries containing inventory data
            filename: Output Excel filename
        """
        # Create DataFrame
        df = pd.DataFrame(data)
        
        # Create Excel workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "Inventory Report"
        
        # Add data to worksheet
        for r in dataframe_to_rows(df, index=False, header=True):
            ws.append(r)
        
        # Define color fills
        fill_critical = PatternFill(start_color=COLOR_CRITICAL, end_color=COLOR_CRITICAL, fill_type="solid")
        fill_low = PatternFill(start_color=COLOR_LOW, end_color=COLOR_LOW, fill_type="solid")
        fill_ok = PatternFill(start_color=COLOR_OK, end_color=COLOR_OK, fill_type="solid")
        
        # Apply color highlighting based on status
        for row in range(2, ws.max_row + 1):  # Start from row 2 (after header)
            status_cell = ws.cell(row=row, column=7)  # Status column (7th column)
            status = status_cell.value
            
            if status == "CRITICAL":
                fill = fill_critical
            elif status == "LOW":
                fill = fill_low
            else:  # OK
                fill = fill_ok
            
            # Apply fill to entire row
            for col in range(1, ws.max_column + 1):
                ws.cell(row=row, column=col).fill = fill
        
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
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width
        
        # Save the file
        wb.save(filename)
        logger.info(f"📊 Excel report saved as: {filename}")
    
    def run_full_process(self):
        """Run the complete inventory processing workflow"""
        logger.info("🚀 Starting inventory processing...")
        
        # Process all inventory
        results = self.process_all_inventory()
        
        # Export to Excel
        self.export_to_excel(results)
        
        # Print summary
        critical_count = sum(1 for r in results if r["Status"] == "CRITICAL")
        low_count = sum(1 for r in results if r["Status"] == "LOW")
        ok_count = sum(1 for r in results if r["Status"] == "OK")
        
        logger.info("📋 INVENTORY SUMMARY")
        logger.info(f"   🔴 Critical: {critical_count}")
        logger.info(f"   🟡 Low: {low_count}")
        logger.info(f"   🟢 OK: {ok_count}")
        logger.info("✅ Inventory processing completed!")

def main():
    """Main function to run the inventory system"""
    processor = InventoryProcessor()
    processor.run_full_process()

if __name__ == "__main__":
    main()
