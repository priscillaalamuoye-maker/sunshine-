import streamlit as st
import pandas as pd
import mysql.connector
from mysql.connector import Error
from datetime import datetime, date
from fpdf import FPDF
import io
import tempfile
import os
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
import re
import traceback
from decimal import Decimal

# Page Config
st.set_page_config(page_title="Sunshine Estate", page_icon="🏠", layout="wide")

# Validation Functions
def validate_email(email):
    """Validate email format"""
    if not email:
        return True
    pattern = r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$'
    return re.match(pattern, email) is not None

def validate_phone(phone):
    """Validate Nigerian phone format"""
    if not phone:
        return False
    clean_phone = re.sub(r'[^\d+]', '', phone)
    # More flexible pattern for Nigerian phones
    pattern = r'^(\+?234|0)?[7-9][0-1]\d{8}$'
    return re.match(pattern, clean_phone) is not None

def format_currency(amount):
    """Format amount as Nigerian Naira"""
    try:
        return f"₦{float(amount):,.2f}"
    except:
        return f"₦0.00"

def format_currency_pdf(amount):
    """Format amount as Nigerian Naira for PDF (uses 'N' to avoid encoding issues)"""
    try:
        return f"N{float(amount):,.2f}"
    except:
        return f"N0.00"

# Database Connection

def get_db():
    try:
        return mysql.connector.connect(
            host="nozomi.proxy.rlwy.net", user="root", password="oaHtEqQJQpMhKhKArkXWXKiyVkeTRKJL", 
            database="sunshine_estate", port=41745, autocommit=False ,
            ssl_verify_cert=False,  
            connection_timeout=30
        )
    except Error as e:
        st.error(f"Database Error: {e}")
        return None

# Estate Manager
class EstateManager:
    def __init__(self):
        self.conn = get_db()
    
    def table_exists(self, table_name):
        """Check if a table exists in the database"""
        cursor = self.conn.cursor()
        try:
            cursor.execute(f"SHOW TABLES LIKE '{table_name}'")
            return cursor.fetchone() is not None
        except Error as e:
            return False
        finally:
            cursor.close()
    
    # Dashboard Stats
    def get_stats(self):
        cursor = self.conn.cursor(dictionary=True)
        try:
            cursor.execute("SELECT COUNT(*) as props FROM properties")
            props = cursor.fetchone()['props']
            
            cursor.execute("SELECT COUNT(*) as residents FROM residents WHERE is_active=1")
            residents = cursor.fetchone()['residents']
            
            cursor.execute("""
                SELECT COALESCE(SUM(amount_paid),0) as monthly 
                FROM payments 
                WHERE MONTH(payment_date)=MONTH(CURDATE()) 
                  AND YEAR(payment_date)=YEAR(CURDATE())
            """)
            monthly = cursor.fetchone()['monthly']
            
            cursor.execute("""
                SELECT COALESCE(SUM(balance),0) as outstanding 
                FROM balances 
                WHERE balance>0 AND year=YEAR(CURDATE())
            """)
            outstanding = cursor.fetchone()['outstanding']
            
            cursor.execute("""
                SELECT p.*, r.name, pt.name as payment_type 
                FROM payments p 
                JOIN residents r ON p.resident_id=r.id 
                LEFT JOIN payment_types pt ON p.payment_type_id=pt.id
                ORDER BY p.payment_date DESC LIMIT 10
            """)
            recent = cursor.fetchall()
            
            return {'props': props, 'residents': residents, 'monthly': monthly, 
                   'outstanding': outstanding, 'recent': recent}
        except Error as e:
            st.error(f"Error fetching stats: {e}")
            return {'props': 0, 'residents': 0, 'monthly': 0, 'outstanding': 0, 'recent': []}
        finally:
            cursor.close()
    
    # Properties - FIXED: Shows resident names
    def get_properties(self):
        cursor = self.conn.cursor(dictionary=True)
        try:
            cursor.execute("""
                SELECT p.*, s.name as street, s.No as street_no, pt.name as type,
                       GROUP_CONCAT(DISTINCT r.name ORDER BY r.name SEPARATOR ', ') as residents
                FROM properties p 
                JOIN streets s ON p.street_id=s.id 
                JOIN property_types pt ON p.type_id=pt.id
                LEFT JOIN residents r ON p.id=r.property_id AND r.is_active=1
                GROUP BY p.id, s.name, s.No, pt.name
                ORDER BY s.name, CAST(p.house_no AS UNSIGNED)
            """)
            return cursor.fetchall()
        except Error as e:
            st.error(f"Error: {e}")
            return []
        finally:
            cursor.close()
    
    def add_property(self, house_no, street_id, type_id, status):
        cursor = self.conn.cursor()
        try:
            # Check for duplicates
            cursor.execute("SELECT id FROM properties WHERE house_no=%s AND street_id=%s", 
                          (house_no, street_id))
            if cursor.fetchone():
                return False, "Property already exists"
            
            cursor.execute("""
                INSERT INTO properties (house_no, street_id, type_id, status) 
                VALUES (%s,%s,%s,%s)
            """, (house_no, street_id, type_id, status))
            self.conn.commit()
            return True, "Property added successfully"
        except Error as e:
            self.conn.rollback()
            return False, f"Error: {e}"
        finally:
            cursor.close()
    
    def update_property(self, property_id, house_no, street_id, type_id, status):
        cursor = self.conn.cursor()
        try:
            # Check if property exists
            cursor.execute("SELECT id FROM properties WHERE id=%s", (property_id,))
            if not cursor.fetchone():
                return False, "Property not found"
            
            # Check for duplicate house number on the same street (excluding current property)
            cursor.execute("""
                SELECT id FROM properties 
                WHERE house_no=%s AND street_id=%s AND id!=%s
            """, (house_no, street_id, property_id))
            if cursor.fetchone():
                return False, "Another property with this house number already exists on this street"
            
            cursor.execute("""
                UPDATE properties 
                SET house_no=%s, street_id=%s, type_id=%s, status=%s 
                WHERE id=%s
            """, (house_no, street_id, type_id, status, property_id))
            self.conn.commit()
            return True, "Property updated successfully"
        except Error as e:
            self.conn.rollback()
            return False, f"Error: {e}"
        finally:
            cursor.close()
    
    def delete_property(self, property_id):
        cursor = self.conn.cursor(dictionary=True)
        try:
            # COMPREHENSIVE CHECK - Check everything that could block deletion
            
            # 1. Check for payments directly
            cursor.execute("""
                SELECT COUNT(*) as cnt FROM payments 
                WHERE property_id=%s
            """, (property_id,))
            result = cursor.fetchone()
            payment_count = result['cnt'] if result else 0
            
            if payment_count > 0:
                return False, f"⛔ Cannot delete property: {payment_count} payment record(s) exist. Delete payments first in the Payments section."
            
            # 2. Check for residents with payments
            cursor.execute("""
                SELECT r.id, r.name, COUNT(p.id) as payment_count
                FROM residents r
                LEFT JOIN payments p ON r.id = p.resident_id
                WHERE r.property_id = %s
                GROUP BY r.id, r.name
                HAVING COUNT(p.id) > 0
            """, (property_id,))
            residents_with_payments = cursor.fetchall()
            
            if residents_with_payments:
                resident_names = [f"{r['name']} ({r['payment_count']} payments)" for r in residents_with_payments]
                return False, f"⛔ Cannot delete property: Residents have payment records:\n" + "\n".join(f"  • {name}" for name in resident_names) + f"\n\nDelete their payments first."
            
            # 3. Check for active residents
            cursor.execute("""
                SELECT COUNT(*) as cnt FROM residents 
                WHERE property_id=%s AND is_active=1
            """, (property_id,))
            result = cursor.fetchone()
            active_count = result['cnt'] if result else 0
            
            if active_count > 0:
                return False, f"⛔ Cannot delete property: {active_count} active resident(s). Deactivate them first."
            
            # 4. Check for any residents (even inactive ones)
            cursor.execute("""
                SELECT COUNT(*) as cnt FROM residents 
                WHERE property_id=%s
            """, (property_id,))
            result = cursor.fetchone()
            total_residents = result['cnt'] if result else 0
            
            if total_residents > 0:
                return False, f"⛔ Cannot delete property: {total_residents} resident record(s) exist. Delete them from the Residents section first."
            
            # 5. Check for balances
            cursor.execute("""
                SELECT COUNT(*) as cnt FROM balances b
                JOIN residents r ON b.resident_id = r.id
                WHERE r.property_id=%s
            """, (property_id,))
            result = cursor.fetchone()
            balance_count = result['cnt'] if result else 0
            
            if balance_count > 0:
                return False, f"⛔ Cannot delete property: {balance_count} balance record(s) exist. Delete residents first."
            
            # All checks passed - safe to delete
            cursor.execute("DELETE FROM properties WHERE id=%s", (property_id,))
            self.conn.commit()
            return True, "✅ Property deleted successfully"
            
        except Error as e:
            self.conn.rollback()
            error_msg = str(e)
            
            # Provide user-friendly error message for foreign key constraint
            if "1451" in error_msg or "foreign key constraint" in error_msg.lower():
                return False, ("⛔ DATABASE CONSTRAINT ERROR: This property is still referenced by other records.\n\n"
                             "This usually means:\n"
                             "1. There are PAYMENT records linked to this property\n"
                             "2. There are RESIDENT records linked to this property\n\n"
                             "ACTION REQUIRED:\n"
                             "• Go to 💰 Payments → Delete all payments for this property\n"
                             "• Go to 👥 Residents → Delete all residents for this property\n"
                             "• Then try deleting the property again\n\n"
                             f"Technical error: {error_msg}")
            
            return False, f"Error: {error_msg}"
        finally:
            cursor.close()
    
    def get_property_deletion_info(self, property_id):
        """Check what's preventing a property from being deleted"""
        cursor = self.conn.cursor(dictionary=True)
        try:
            info = {
                'can_delete': True,
                'active_residents': 0,
                'inactive_residents': 0,
                'total_payments': 0,
                'reasons': []
            }
            
            # Check active residents
            cursor.execute("""
                SELECT COUNT(*) as cnt FROM residents 
                WHERE property_id=%s AND is_active=1
            """, (property_id,))
            result = cursor.fetchone()
            info['active_residents'] = result['cnt'] if result else 0
            
            # Check inactive residents
            cursor.execute("""
                SELECT COUNT(*) as cnt FROM residents 
                WHERE property_id=%s AND is_active=0
            """, (property_id,))
            result = cursor.fetchone()
            info['inactive_residents'] = result['cnt'] if result else 0
            
            # Check payments
            cursor.execute("""
                SELECT COUNT(*) as cnt FROM payments 
                WHERE property_id=%s
            """, (property_id,))
            result = cursor.fetchone()
            info['total_payments'] = result['cnt'] if result else 0
            
            # Build reasons list
            if info['active_residents'] > 0:
                info['can_delete'] = False
                info['reasons'].append(f"{info['active_residents']} active resident(s)")
            
            if info['inactive_residents'] > 0:
                info['can_delete'] = False
                info['reasons'].append(f"{info['inactive_residents']} inactive resident(s)")
            
            if info['total_payments'] > 0:
                info['can_delete'] = False
                info['reasons'].append(f"{info['total_payments']} payment record(s)")
            
            return info
        except Error:
            return None
        finally:
            cursor.close()
    
    # Residents - COMPLETE CRUD
    def get_residents(self, include_inactive_only=False, include_all=False):
        cursor = self.conn.cursor(dictionary=True)
        try:
            query = """
                SELECT r.*, p.house_no, s.name as street, s.No as street_no,
                       COALESCE(b.balance, 0) as current_balance
                FROM residents r 
                LEFT JOIN properties p ON r.property_id=p.id 
                LEFT JOIN streets s ON p.street_id=s.id 
                LEFT JOIN balances b ON r.id=b.resident_id AND b.year=YEAR(CURDATE())
            """
            
            # Add status filter
            if include_inactive_only:
                query += " WHERE r.is_active=0"
            elif not include_all:
                query += " WHERE r.is_active=1"  # Default: active only
            # If include_all is True, don't add WHERE clause
            
            query += " ORDER BY r.name"
            
            cursor.execute(query)
            return cursor.fetchall()
        except Error as e:
            st.error(f"Error: {e}")
            return []
        finally:
            cursor.close()
    
    def get_filtered_residents(self, payment_status, year, occupancy_type, street, status_filter="Active Only"):
        """Get residents with filters applied"""
        cursor = self.conn.cursor(dictionary=True)
        try:
            # Build dynamic query based on filters
            query = """
                SELECT r.*, p.house_no, s.name as street, s.No as street_no,
                       COALESCE(b.balance, 0) as balance,
                       COALESCE(b.total_paid, 0) as total_paid,
                       COALESCE(b.total_due, 0) as total_due,
                       CASE 
                           WHEN b.balance IS NULL OR b.balance = b.total_due THEN 'No Payment'
                           WHEN b.balance <= 0 THEN 'Fully Paid'
                           WHEN b.balance < b.total_due THEN 'Partial Payment'
                           ELSE 'Outstanding'
                       END as payment_status
                FROM residents r 
                LEFT JOIN properties p ON r.property_id=p.id 
                LEFT JOIN streets s ON p.street_id=s.id 
            """
            
            # Add year filter to join
            if year != "All":
                query += f" LEFT JOIN balances b ON r.id=b.resident_id AND b.year={year}"
            else:
                query += " LEFT JOIN balances b ON r.id=b.resident_id AND b.year=YEAR(CURDATE())"
            
            # Add status filter (active/inactive/all)
            if status_filter == "Active Only":
                query += " WHERE r.is_active=1"
            elif status_filter == "Inactive Only":
                query += " WHERE r.is_active=0"
            else:  # "All Residents"
                query += " WHERE 1=1"  # Show all
            
            params = []
            
            # Add occupancy type filter
            if occupancy_type != "All":
                query += " AND r.occupancy_type=%s"
                params.append(occupancy_type)
            
            # Add street filter
            if street != "All":
                query += " AND s.name=%s"
                params.append(street)
            
            query += " ORDER BY r.name"
            
            cursor.execute(query, params)
            results = cursor.fetchall()
            
            # Apply payment status filter (post-query since it's calculated)
            if payment_status != "All":
                results = [r for r in results if r['payment_status'] == payment_status]
            
            return results
            
        except Error as e:
            st.error(f"Error: {e}")
            return []
        finally:
            cursor.close()
    
    def get_resident_payment_history(self, resident_id):
        """Get payment history by year for a resident"""
        cursor = self.conn.cursor(dictionary=True)
        try:
            # Get all years with payments
            cursor.execute("""
                SELECT DISTINCT service_year as year
                FROM payments
                WHERE resident_id=%s
                ORDER BY service_year DESC
            """, (resident_id,))
            years = [row['year'] for row in cursor.fetchall()]
            
            # Also get years from balances table
            cursor.execute("""
                SELECT DISTINCT year
                FROM balances
                WHERE resident_id=%s
                ORDER BY year DESC
            """, (resident_id,))
            balance_years = [row['year'] for row in cursor.fetchall()]
            
            # Combine and deduplicate years
            all_years = sorted(list(set(years + balance_years)), reverse=True)
            
            history = {}
            for year in all_years:
                # Get payment info for the year
                cursor.execute("""
                    SELECT 
                        SUM(amount_paid) as total_paid,
                        COUNT(*) as payment_count
                    FROM payments
                    WHERE resident_id=%s AND service_year=%s
                """, (resident_id, year))
                payment_result = cursor.fetchone()
                
                # Get balance for that year
                cursor.execute("""
                    SELECT total_due, total_paid, balance, last_payment_date
                    FROM balances
                    WHERE resident_id=%s AND year=%s
                """, (resident_id, year))
                balance_info = cursor.fetchone()
                
                # Calculate outstanding brought forward (from previous year)
                outstanding_bf = 0
                if year > min(all_years):
                    cursor.execute("""
                        SELECT balance FROM balances 
                        WHERE resident_id=%s AND year=%s
                    """, (resident_id, year - 1))
                    prev_balance = cursor.fetchone()
                    if prev_balance and prev_balance['balance'] > 0:
                        outstanding_bf = prev_balance['balance']
                
                history[year] = {
                    'total_paid': payment_result['total_paid'] or 0 if payment_result else 0,
                    'payment_count': payment_result['payment_count'] or 0 if payment_result else 0,
                    'balance': balance_info['balance'] if balance_info else 0,
                    'total_due': balance_info['total_due'] if balance_info else 240000,
                    'outstanding_brought_forward': outstanding_bf,
                    'last_payment_date': balance_info['last_payment_date'] if balance_info else None
                }
            
            return history
        except Error as e:
            st.error(f"Error fetching payment history: {e}")
            return {}
        finally:
            cursor.close()
    
    def add_resident(self, name, property_id, phone, email, occupancy_type, join_date):
        cursor = self.conn.cursor()
        try:
            if not name or not phone:
                return False, None, "Name and phone are required"
            
            if not validate_phone(phone):
                return False, None, "Invalid phone number format"
            
            if email and not validate_email(email):
                return False, None, "Invalid email format"
            
            cursor.execute("""
                INSERT INTO residents (name, property_id, phone, email, occupancy_type, join_date, is_active) 
                VALUES (%s,%s,%s,%s,%s,%s,1)
            """, (name, property_id, phone, email, occupancy_type, join_date))
            
            resident_id = cursor.lastrowid
            
            # Create balance record for current year
            current_year = datetime.now().year
            cursor.execute("""
                INSERT INTO balances (resident_id, year, total_due, total_paid, balance) 
                VALUES (%s, %s, 240000, 0, 240000)
            """, (resident_id, current_year))
            
            # Update property status
            cursor.execute("UPDATE properties SET status='Occupied' WHERE id=%s", (property_id,))
            
            self.conn.commit()
            return True, resident_id, "Resident added successfully"
        except Error as e:
            self.conn.rollback()
            return False, None, f"Error: {e}"
        finally:
            cursor.close()
    
    def update_resident(self, resident_id, name, property_id, phone, email, occupancy_type):
        cursor = self.conn.cursor(dictionary=True)
        try:
            if not name or not phone:
                return False, "Name and phone are required"
            
            if not validate_phone(phone):
                return False, "Invalid phone format"
            
            if email and not validate_email(email):
                return False, "Invalid email format"
            
            # Get old property
            cursor.execute("SELECT property_id FROM residents WHERE id=%s", (resident_id,))
            result = cursor.fetchone()
            old_property_id = result['property_id'] if result else None
            
            # Update resident
            cursor.execute("""
                UPDATE residents 
                SET name=%s, property_id=%s, phone=%s, email=%s, occupancy_type=%s 
                WHERE id=%s
            """, (name, property_id, phone, email, occupancy_type, resident_id))
            
            # Update property statuses if property changed
            if old_property_id != property_id:
                # Mark new property as occupied
                cursor.execute("UPDATE properties SET status='Occupied' WHERE id=%s", (property_id,))
                
                # Check if old property still has residents
                if old_property_id:
                    cursor.execute("""
                        SELECT COUNT(*) as cnt FROM residents 
                        WHERE property_id=%s AND is_active=1
                    """, (old_property_id,))
                    result = cursor.fetchone()
                    if result and result['cnt'] == 0:
                        cursor.execute("UPDATE properties SET status='Vacant' WHERE id=%s", (old_property_id,))
            
            self.conn.commit()
            return True, "Resident updated successfully"
        except Error as e:
            self.conn.rollback()
            return False, f"Error: {e}"
        finally:
            cursor.close()
    
    def delete_resident(self, resident_id, force_delete=False):
        cursor = self.conn.cursor(dictionary=True)
        try:
            # Check for payments first - CRITICAL
            cursor.execute("""
                SELECT COUNT(*) as cnt FROM payments 
                WHERE resident_id=%s
            """, (resident_id,))
            result = cursor.fetchone()
            payment_count = result['cnt'] if result else 0
            
            if payment_count > 0:
                return False, f"⛔ Cannot delete resident: {payment_count} payment record(s) exist. Delete all payments first in the Payments section."
            
            # Check for outstanding balance
            cursor.execute("""
                SELECT COALESCE(SUM(balance), 0) as total 
                FROM balances 
                WHERE resident_id=%s AND balance>0
            """, (resident_id,))
            result = cursor.fetchone()
            balance = result['total'] if result else 0
            
            if balance > 0 and not force_delete:
                return False, f"⛔ Cannot delete resident with outstanding balance of {format_currency(balance)}. Check 'Clear balance on deactivate' to proceed."
            
            # If force_delete, clear all balance records
            if force_delete:
                cursor.execute("DELETE FROM balances WHERE resident_id=%s", (resident_id,))
            
            # Get property before deactivating
            cursor.execute("SELECT property_id FROM residents WHERE id=%s", (resident_id,))
            result = cursor.fetchone()
            property_id = result['property_id'] if result else None
            
            # Deactivate resident (set is_active=0) - safer than permanent deletion
            cursor.execute("UPDATE residents SET is_active=0 WHERE id=%s", (resident_id,))
            
            # Update property status if no active residents left
            if property_id:
                cursor.execute("""
                    SELECT COUNT(*) as cnt FROM residents 
                    WHERE property_id=%s AND is_active=1
                """, (property_id,))
                result = cursor.fetchone()
                if result and result['cnt'] == 0:
                    cursor.execute("UPDATE properties SET status='Vacant' WHERE id=%s", (property_id,))
            
            self.conn.commit()
            if force_delete and balance > 0:
                return True, f"✅ Resident deactivated successfully (cleared balance of {format_currency(balance)})"
            return True, "✅ Resident deactivated successfully"
        except Error as e:
            self.conn.rollback()
            error_msg = str(e)
            
            if "1451" in error_msg or "foreign key constraint" in error_msg.lower():
                return False, ("⛔ DATABASE CONSTRAINT ERROR: Cannot delete resident.\n\n"
                             "This resident has PAYMENT records.\n\n"
                             "ACTION REQUIRED:\n"
                             "• Go to 💰 Payments → View All Payments\n"
                             "• Search for this resident's payments\n"
                             "• Delete each payment record\n"
                             "• Then try deleting the resident again\n\n"
                             f"Technical error: {error_msg}")
            
            return False, f"Error: {error_msg}"
        finally:
            cursor.close()
    
    def reactivate_resident(self, resident_id):
        """Reactivate a deactivated resident"""
        cursor = self.conn.cursor(dictionary=True)
        try:
            # Check if resident exists and is inactive
            cursor.execute("SELECT * FROM residents WHERE id=%s", (resident_id,))
            resident = cursor.fetchone()
            
            if not resident:
                return False, "Resident not found"
            
            if resident['is_active'] == 1:
                return False, "Resident is already active"
            
            # Reactivate resident
            cursor.execute("UPDATE residents SET is_active=1 WHERE id=%s", (resident_id,))
            
            # Update property status to Occupied
            property_id = resident['property_id']
            if property_id:
                cursor.execute("UPDATE properties SET status='Occupied' WHERE id=%s", (property_id,))
            
            self.conn.commit()
            return True, "✅ Resident reactivated successfully"
        except Error as e:
            self.conn.rollback()
            return False, f"Error: {e}"
        finally:
            cursor.close()
    
    # Payments
    def add_payment(self, resident_id, property_id, amount_paid, payment_date, service_year, 
                   payment_type_id, payment_method_id, bank_account_id, payment_description):
        cursor = self.conn.cursor(dictionary=True)
        try:
            if amount_paid <= 0:
                return False, None, "Payment amount must be greater than zero"
            
            # Convert to Decimal for consistency
            from decimal import Decimal
            amount_paid = Decimal(str(amount_paid))
            
            # Get total due for the year
            cursor.execute("""
                SELECT total_due, total_paid FROM balances 
                WHERE resident_id=%s AND year=%s
            """, (resident_id, service_year))
            balance_record = cursor.fetchone()
            
            if balance_record:
                total_due = Decimal(str(balance_record['total_due']))
                current_paid = Decimal(str(balance_record['total_paid']))
            else:
                total_due = Decimal('240000')
                current_paid = Decimal('0')
            
            # Calculate balance after this payment
            new_total_paid = current_paid + amount_paid
            balance_due = total_due - new_total_paid
            
            # Generate receipt number with date format: REC-YYYY-MM-DD-XXX
            today = datetime.now()
            date_prefix = today.strftime("%Y-%m-%d")
            cursor.execute("""
                SELECT COUNT(*) as cnt FROM payments 
                WHERE receipt_no LIKE %s
            """, (f"REC-{date_prefix}-%",))
            count = cursor.fetchone()['cnt'] + 1
            receipt_no = f"REC-{date_prefix}-{count:03d}"
            
            # Insert payment
            receipt_issued_date = datetime.now().date()
            cursor.execute("""
                INSERT INTO payments (
                    receipt_no, receipt_issued_date, payment_date, resident_id, property_id,
                    amount_due, amount_paid, balance_due, bank_account_id, payment_method_id,
                    payment_type_id, payment_description, service_year
                ) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
            """, (receipt_no, receipt_issued_date, payment_date, resident_id, property_id,
                  float(total_due), float(amount_paid), float(balance_due), bank_account_id, payment_method_id,
                  payment_type_id, payment_description, service_year))
            
            # Update balance
            self.update_balance_after_payment(resident_id, service_year, float(amount_paid), payment_date)
            
            self.conn.commit()
            return True, receipt_no, "Payment recorded successfully"
        except Error as e:
            self.conn.rollback()
            return False, None, f"Error: {e}"
        finally:
            cursor.close()
    
    def update_balance_after_payment(self, resident_id, year, amount_paid, payment_date):
        """Update resident balance after payment"""
        cursor = self.conn.cursor(dictionary=True)
        try:
            from decimal import Decimal
            amount_paid = Decimal(str(amount_paid))
            
            # Check if balance record exists for the year
            cursor.execute("""
                SELECT * FROM balances WHERE resident_id=%s AND year=%s
            """, (resident_id, year))
            balance_record = cursor.fetchone()
            
            if balance_record:
                # Update existing balance
                total_due = Decimal(str(balance_record['total_due']))
                current_paid = Decimal(str(balance_record['total_paid']))
                new_total_paid = current_paid + amount_paid
                new_balance = total_due - new_total_paid
                
                cursor.execute("""
                    UPDATE balances 
                    SET total_paid=%s, balance=%s, last_payment_date=%s
                    WHERE resident_id=%s AND year=%s
                """, (float(new_total_paid), float(new_balance), payment_date, resident_id, year))
            else:
                # Create new balance record
                total_due = Decimal('240000')
                new_balance = total_due - amount_paid
                
                cursor.execute("""
                    INSERT INTO balances (resident_id, year, total_due, total_paid, balance, last_payment_date)
                    VALUES (%s, %s, %s, %s, %s, %s)
                """, (resident_id, year, float(total_due), float(amount_paid), float(new_balance), payment_date))
            
        except Error as e:
            raise e
    
    def carry_forward_outstanding(self, resident_id, from_year, to_year):
        """Carry forward outstanding balance to next year"""
        cursor = self.conn.cursor(dictionary=True)
        try:
            from decimal import Decimal
            
            # Get balance from previous year
            cursor.execute("""
                SELECT balance, total_due FROM balances 
                WHERE resident_id=%s AND year=%s
            """, (resident_id, from_year))
            prev_balance_record = cursor.fetchone()
            
            if prev_balance_record and Decimal(str(prev_balance_record['balance'])) > 0:
                outstanding = Decimal(str(prev_balance_record['balance']))
                
                # Check if record exists for new year
                cursor.execute("""
                    SELECT * FROM balances WHERE resident_id=%s AND year=%s
                """, (resident_id, to_year))
                current_year_balance = cursor.fetchone()
                
                # New total due = standard charge + outstanding
                new_total_due = Decimal('240000') + outstanding
                
                if current_year_balance:
                    # Update existing record
                    current_paid = Decimal(str(current_year_balance['total_paid']))
                    new_balance = new_total_due - current_paid
                    cursor.execute("""
                        UPDATE balances 
                        SET total_due=%s, balance=%s
                        WHERE resident_id=%s AND year=%s
                    """, (float(new_total_due), float(new_balance), resident_id, to_year))
                else:
                    # Create new record with outstanding
                    cursor.execute("""
                        INSERT INTO balances (resident_id, year, total_due, total_paid, balance)
                        VALUES (%s, %s, %s, 0, %s)
                    """, (resident_id, to_year, float(new_total_due), float(new_total_due)))
                
                self.conn.commit()
                return True, f"Outstanding {format_currency(float(outstanding))} carried forward to {to_year}"
            else:
                return False, "No outstanding balance to carry forward"
                
        except Error as e:
            self.conn.rollback()
            return False, f"Error: {e}"
        finally:
            cursor.close()
    
    def delete_payment(self, payment_id):
        cursor = self.conn.cursor(dictionary=True)
        try:
            # Get payment details
            cursor.execute("SELECT * FROM payments WHERE id=%s", (payment_id,))
            payment = cursor.fetchone()
            if not payment:
                return False, "Payment not found"
            
            # Update balance
            cursor.execute("""
                UPDATE balances 
                SET total_paid = total_paid - %s,
                    balance = balance + %s
                WHERE resident_id=%s AND year=%s
            """, (payment['amount_paid'], payment['amount_paid'], payment['resident_id'], payment['service_year']))
            
            # Delete payment
            cursor.execute("DELETE FROM payments WHERE id=%s", (payment_id,))
            
            self.conn.commit()
            return True, "Payment deleted successfully"
        except Error as e:
            self.conn.rollback()
            return False, f"Error: {e}"
        finally:
            cursor.close()
    
    def get_resident_payments(self, resident_id):
        cursor = self.conn.cursor(dictionary=True)
        try:
            cursor.execute("""
                SELECT p.*, pt.name as payment_type, pt.code as payment_code,
                       pm.name as payment_method_name
                FROM payments p 
                LEFT JOIN payment_types pt ON p.payment_type_id=pt.id
                LEFT JOIN payment_methods pm ON p.payment_method_id=pm.id
                WHERE p.resident_id=%s
                ORDER BY p.payment_date DESC
            """, (resident_id,))
            return cursor.fetchall()
        except Error as e:
            st.error(f"Error: {e}")
            return []
        finally:
            cursor.close()
    
    def search_residents(self, search_term):
        cursor = self.conn.cursor(dictionary=True)
        try:
            cursor.execute("""
                SELECT r.*, p.house_no, s.name as street, s.No as street_no,
                       COALESCE(b.balance, 0) as balance,
                       COALESCE(b.total_paid, 0) as total_paid
                FROM residents r
                LEFT JOIN properties p ON r.property_id=p.id
                LEFT JOIN streets s ON p.street_id=s.id
                LEFT JOIN balances b ON r.id=b.resident_id AND b.year=YEAR(CURDATE())
                WHERE r.is_active=1 AND (
                    r.name LIKE %s OR 
                    r.phone LIKE %s OR 
                    r.email LIKE %s
                )
                ORDER BY r.name
            """, (f"%{search_term}%", f"%{search_term}%", f"%{search_term}%"))
            return cursor.fetchall()
        except Error as e:
            st.error(f"Error: {e}")
            return []
        finally:
            cursor.close()
    
    # Excel Upload Processing - SUPPORTS ALL TABLES
    def process_excel_upload(self, uploaded_file):
        """Process uploaded Excel file and distribute data to database tables based on sheet names"""
        results = {
            'success': 0,
            'errors': [],
            'warnings': [],
            'processed_tables': {}
        }
        
        try:
            file_extension = uploaded_file.name.lower().split('.')[-1]
            
            # Read file based on extension
            if file_extension == 'csv':
                # CSV - single sheet, assume it's for residents/payments
                df = pd.read_csv(uploaded_file)
                sheets = {'data': df}
            elif file_extension == 'xls':
                # Old Excel format
                sheets = pd.read_excel(uploaded_file, sheet_name=None, engine='xlrd')
            elif file_extension == 'xlsx':
                # New Excel format
                sheets = pd.read_excel(uploaded_file, sheet_name=None, engine='openpyxl')
            else:
                results['errors'].append("Unsupported file format. Use .xlsx, .xls, or .csv")
                return results
            
            # Define all supported tables with their required columns
            table_configs = {
                'streets': {
                    'required': ['name'],
                    'optional': ['No', 'no'],
                    'handler': self._import_streets
                },
                'property_types': {
                    'required': ['name'],
                    'optional': ['charge_amount'],
                    'handler': self._import_property_types
                },
                'properties': {
                    'required': ['house_no', 'street_id', 'type_id'],
                    'optional': ['status'],
                    'handler': self._import_properties
                },
                'residents': {
                    'required': ['name', 'phone'],
                    'optional': ['email', 'property_id', 'occupancy_type', 'join_date'],
                    'handler': self._import_residents
                },
                'payment_types': {
                    'required': ['code', 'name'],
                    'optional': ['description'],
                    'handler': self._import_payment_types
                },
                'payment_methods': {
                    'required': ['name'],
                    'optional': ['description'],
                    'handler': self._import_payment_methods
                },
                'bank_accounts': {
                    'required': ['bank_name', 'account_name', 'account_number'],
                    'optional': ['branch', 'is_active'],
                    'handler': self._import_bank_accounts
                },
                'payments': {
                    'required': ['resident_id', 'amount_paid', 'service_year'],
                    'optional': ['payment_date', 'payment_type_id', 'payment_method_id', 'payment_description'],
                    'handler': self._import_payments
                },
                'balances': {
                    'required': ['resident_id', 'year'],
                    'optional': ['total_due', 'total_paid', 'balance'],
                    'handler': self._import_balances
                }
            }
            
            # Process each sheet
            for sheet_name, df in sheets.items():
                sheet_name_lower = sheet_name.lower().strip().replace(' ', '_')
                
                # Normalize column names
                df.columns = df.columns.str.strip().str.lower().str.replace(' ', '_')
                
                # Try to match sheet name to a table
                matched_table = None
                for table_name in table_configs.keys():
                    if table_name in sheet_name_lower or sheet_name_lower in table_name:
                        matched_table = table_name
                        break
                
                # If CSV or single sheet without table name, check columns to determine table
                if not matched_table and len(sheets) == 1:
                    matched_table = self._detect_table_from_columns(df.columns.tolist(), table_configs)
                
                if matched_table:
                    # Check if table exists
                    if not self.table_exists(matched_table):
                        results['warnings'].append(f"⚠️ Table '{matched_table}' does not exist in database - skipping sheet '{sheet_name}'")
                        continue
                    
                    # Validate required columns
                    config = table_configs[matched_table]
                    missing_cols = [col for col in config['required'] if col not in df.columns]
                    
                    if missing_cols:
                        results['warnings'].append(f"⚠️ Sheet '{sheet_name}': Missing required columns for {matched_table}: {', '.join(missing_cols)}")
                        continue
                    
                    # Process the data
                    st.info(f"📋 Processing sheet '{sheet_name}' as table '{matched_table}' ({len(df)} rows)")
                    
                    try:
                        table_results = config['handler'](df, sheet_name)
                        results['success'] += table_results['success']
                        results['errors'].extend(table_results['errors'])
                        results['warnings'].extend(table_results['warnings'])
                        results['processed_tables'][matched_table] = table_results['success']
                    except Exception as e:
                        results['errors'].append(f"❌ Error processing {matched_table} from sheet '{sheet_name}': {str(e)}")
                else:
                    results['warnings'].append(f"⚠️ Sheet '{sheet_name}' does not match any known table - skipping")
            
            # Commit all changes
            if results['success'] > 0:
                self.conn.commit()
            else:
                self.conn.rollback()
            
        except Exception as e:
            self.conn.rollback()
            results['errors'].append(f"❌ File processing error: {str(e)}")
            results['errors'].append(traceback.format_exc())
        
        return results
    
    def _detect_table_from_columns(self, columns, table_configs):
        """Detect which table the data belongs to based on columns"""
        for table_name, config in table_configs.items():
            required_cols = config['required']
            if all(col in columns for col in required_cols):
                return table_name
        return None
    
    # Import handlers for each table
    def _import_streets(self, df, sheet_name):
        results = {'success': 0, 'errors': [], 'warnings': []}
        cursor = self.conn.cursor(dictionary=True)
        
        try:
            for idx, row in df.iterrows():
                try:
                    name = str(row['name']).strip()
                    no = str(row.get('no', row.get('No', ''))).strip() if 'no' in row or 'No' in row else None
                    
                    if not name:
                        results['warnings'].append(f"Row {idx+2}: Empty street name")
                        continue
                    
                    # Check if exists
                    cursor.execute("SELECT id FROM streets WHERE name=%s", (name,))
                    if cursor.fetchone():
                        results['warnings'].append(f"Row {idx+2}: Street '{name}' already exists")
                        continue
                    
                    cursor.execute("INSERT INTO streets (name, No) VALUES (%s, %s)", (name, no))
                    results['success'] += 1
                    
                except Exception as e:
                    results['errors'].append(f"Row {idx+2}: {str(e)}")
        finally:
            cursor.close()
        
        return results
    
    def _import_property_types(self, df, sheet_name):
        results = {'success': 0, 'errors': [], 'warnings': []}
        cursor = self.conn.cursor(dictionary=True)
        
        try:
            for idx, row in df.iterrows():
                try:
                    name = str(row['name']).strip()
                    charge_amount = float(row.get('charge_amount', 240000.00))
                    
                    if not name:
                        results['warnings'].append(f"Row {idx+2}: Empty property type name")
                        continue
                    
                    cursor.execute("SELECT id FROM property_types WHERE name=%s", (name,))
                    if cursor.fetchone():
                        results['warnings'].append(f"Row {idx+2}: Property type '{name}' already exists")
                        continue
                    
                    cursor.execute("INSERT INTO property_types (name, charge_amount) VALUES (%s, %s)", 
                                 (name, charge_amount))
                    results['success'] += 1
                    
                except Exception as e:
                    results['errors'].append(f"Row {idx+2}: {str(e)}")
        finally:
            cursor.close()
        
        return results
    
    def _import_properties(self, df, sheet_name):
        results = {'success': 0, 'errors': [], 'warnings': []}
        cursor = self.conn.cursor(dictionary=True)
        
        try:
            for idx, row in df.iterrows():
                try:
                    house_no = str(row['house_no']).strip()
                    street_id = int(row['street_id'])
                    type_id = int(row['type_id'])
                    status = str(row.get('status', 'Vacant')).strip()
                    
                    # Check if property exists
                    cursor.execute("SELECT id FROM properties WHERE house_no=%s AND street_id=%s", 
                                 (house_no, street_id))
                    if cursor.fetchone():
                        results['warnings'].append(f"Row {idx+2}: Property {house_no} on street {street_id} already exists")
                        continue
                    
                    cursor.execute("""
                        INSERT INTO properties (house_no, street_id, type_id, status) 
                        VALUES (%s, %s, %s, %s)
                    """, (house_no, street_id, type_id, status))
                    results['success'] += 1
                    
                except Exception as e:
                    results['errors'].append(f"Row {idx+2}: {str(e)}")
        finally:
            cursor.close()
        
        return results
    
    def _import_residents(self, df, sheet_name):
        results = {'success': 0, 'errors': [], 'warnings': []}
        cursor = self.conn.cursor(dictionary=True)
        
        try:
            for idx, row in df.iterrows():
                try:
                    name = str(row['name']).strip()
                    phone = str(row['phone']).strip()
                    email = str(row.get('email', '')).strip() if pd.notna(row.get('email')) else None
                    property_id = int(row['property_id']) if 'property_id' in row and pd.notna(row['property_id']) else None
                    occupancy_type = str(row.get('occupancy_type', 'TENANT')).strip().upper()
                    join_date = row.get('join_date', datetime.now().date())
                    
                    if not validate_phone(phone):
                        results['warnings'].append(f"Row {idx+2}: Invalid phone format for {name}")
                        continue
                    
                    # Check if resident exists
                    cursor.execute("SELECT id FROM residents WHERE phone=%s", (phone,))
                    existing = cursor.fetchone()
                    
                    if existing:
                        # Update existing
                        cursor.execute("""
                            UPDATE residents SET name=%s, email=%s, property_id=%s, occupancy_type=%s 
                            WHERE id=%s
                        """, (name, email, property_id, occupancy_type, existing['id']))
                        results['warnings'].append(f"Row {idx+2}: Updated existing resident {name}")
                    else:
                        # Insert new
                        cursor.execute("""
                            INSERT INTO residents (name, phone, email, property_id, occupancy_type, join_date, is_active)
                            VALUES (%s, %s, %s, %s, %s, %s, 1)
                        """, (name, phone, email, property_id, occupancy_type, join_date))
                        results['success'] += 1
                    
                except Exception as e:
                    results['errors'].append(f"Row {idx+2}: {str(e)}")
        finally:
            cursor.close()
        
        return results
    
    def _import_payment_types(self, df, sheet_name):
        results = {'success': 0, 'errors': [], 'warnings': []}
        cursor = self.conn.cursor(dictionary=True)
        
        try:
            for idx, row in df.iterrows():
                try:
                    code = str(row['code']).strip()
                    name = str(row['name']).strip()
                    description = str(row.get('description', '')).strip() if pd.notna(row.get('description')) else None
                    
                    cursor.execute("SELECT id FROM payment_types WHERE code=%s", (code,))
                    if cursor.fetchone():
                        results['warnings'].append(f"Row {idx+2}: Payment type code '{code}' already exists")
                        continue
                    
                    cursor.execute("INSERT INTO payment_types (code, name, description) VALUES (%s, %s, %s)",
                                 (code, name, description))
                    results['success'] += 1
                    
                except Exception as e:
                    results['errors'].append(f"Row {idx+2}: {str(e)}")
        finally:
            cursor.close()
        
        return results
    
    def _import_payment_methods(self, df, sheet_name):
        results = {'success': 0, 'errors': [], 'warnings': []}
        cursor = self.conn.cursor(dictionary=True)
        
        try:
            for idx, row in df.iterrows():
                try:
                    name = str(row['name']).strip()
                    description = str(row.get('description', '')).strip() if pd.notna(row.get('description')) else None
                    
                    cursor.execute("SELECT id FROM payment_methods WHERE name=%s", (name,))
                    if cursor.fetchone():
                        results['warnings'].append(f"Row {idx+2}: Payment method '{name}' already exists")
                        continue
                    
                    cursor.execute("INSERT INTO payment_methods (name, description) VALUES (%s, %s)",
                                 (name, description))
                    results['success'] += 1
                    
                except Exception as e:
                    results['errors'].append(f"Row {idx+2}: {str(e)}")
        finally:
            cursor.close()
        
        return results
    
    def _import_bank_accounts(self, df, sheet_name):
        results = {'success': 0, 'errors': [], 'warnings': []}
        cursor = self.conn.cursor(dictionary=True)
        
        try:
            for idx, row in df.iterrows():
                try:
                    bank_name = str(row['bank_name']).strip()
                    account_name = str(row['account_name']).strip()
                    account_number = str(row['account_number']).strip()
                    branch = str(row.get('branch', '')).strip() if pd.notna(row.get('branch')) else None
                    is_active = bool(row.get('is_active', True))
                    
                    cursor.execute("SELECT id FROM bank_accounts WHERE account_number=%s", (account_number,))
                    if cursor.fetchone():
                        results['warnings'].append(f"Row {idx+2}: Account number '{account_number}' already exists")
                        continue
                    
                    cursor.execute("""
                        INSERT INTO bank_accounts (bank_name, account_name, account_number, branch, is_active)
                        VALUES (%s, %s, %s, %s, %s)
                    """, (bank_name, account_name, account_number, branch, is_active))
                    results['success'] += 1
                    
                except Exception as e:
                    results['errors'].append(f"Row {idx+2}: {str(e)}")
        finally:
            cursor.close()
        
        return results
    
    def _import_payments(self, df, sheet_name):
        results = {'success': 0, 'errors': [], 'warnings': []}
        cursor = self.conn.cursor(dictionary=True)
        
        try:
            for idx, row in df.iterrows():
                try:
                    resident_id = int(row['resident_id'])
                    amount_paid = float(row['amount_paid'])
                    service_year = int(row['service_year'])
                    payment_date = row.get('payment_date', datetime.now().date())
                    payment_type_id = int(row.get('payment_type_id', 1))
                    payment_method_id = int(row.get('payment_method_id', 2))
                    payment_description = str(row.get('payment_description', 'Imported from Excel')).strip()
                    
                    # Get resident property
                    cursor.execute("SELECT property_id FROM residents WHERE id=%s", (resident_id,))
                    resident = cursor.fetchone()
                    if not resident:
                        results['errors'].append(f"Row {idx+2}: Resident ID {resident_id} not found")
                        continue
                    
                    property_id = resident['property_id']
                    
                    # Generate receipt number
                    today = datetime.now()
                    date_prefix = today.strftime("%Y-%m-%d")
                    cursor.execute("SELECT COUNT(*) as cnt FROM payments WHERE receipt_no LIKE %s", 
                                 (f"REC-{date_prefix}-%",))
                    count = cursor.fetchone()['cnt'] + 1
                    receipt_no = f"REC-{date_prefix}-{count:03d}"
                    
                    # Calculate balance
                    cursor.execute("SELECT total_due, total_paid FROM balances WHERE resident_id=%s AND year=%s",
                                 (resident_id, service_year))
                    balance_info = cursor.fetchone()
                    
                    if balance_info:
                        total_due = balance_info['total_due']
                        current_paid = balance_info['total_paid']
                    else:
                        total_due = 240000.00
                        current_paid = 0
                    
                    balance_due = total_due - (current_paid + amount_paid)
                    
                    cursor.execute("""
                        INSERT INTO payments (
                            receipt_no, receipt_issued_date, payment_date, resident_id, property_id,
                            amount_due, amount_paid, balance_due, bank_account_id, payment_method_id,
                            payment_type_id, payment_description, service_year
                        ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                    """, (receipt_no, datetime.now().date(), payment_date, resident_id, property_id,
                          total_due, amount_paid, balance_due, 1, payment_method_id,
                          payment_type_id, payment_description, service_year))
                    
                    # Update balance
                    self.update_balance_after_payment(resident_id, service_year, amount_paid, payment_date)
                    
                    results['success'] += 1
                    
                except Exception as e:
                    results['errors'].append(f"Row {idx+2}: {str(e)}")
        finally:
            cursor.close()
        
        return results
    
    def _import_balances(self, df, sheet_name):
        results = {'success': 0, 'errors': [], 'warnings': []}
        cursor = self.conn.cursor(dictionary=True)
        
        try:
            for idx, row in df.iterrows():
                try:
                    resident_id = int(row['resident_id'])
                    year = int(row['year'])
                    total_due = float(row.get('total_due', 240000.00))
                    total_paid = float(row.get('total_paid', 0))
                    balance = float(row.get('balance', total_due - total_paid))
                    
                    cursor.execute("""
                        INSERT INTO balances (resident_id, year, total_due, total_paid, balance)
                        VALUES (%s, %s, %s, %s, %s)
                        ON DUPLICATE KEY UPDATE total_due=%s, total_paid=%s, balance=%s
                    """, (resident_id, year, total_due, total_paid, balance, total_due, total_paid, balance))
                    results['success'] += 1
                    
                except Exception as e:
                    results['errors'].append(f"Row {idx+2}: {str(e)}")
        finally:
            cursor.close()
        
        return results
    
    
    # Lookup helpers
    def get_streets(self):
        cursor = self.conn.cursor(dictionary=True)
        try:
            cursor.execute("SELECT * FROM streets ORDER BY name, No")
            return cursor.fetchall()
        except Error:
            return []
        finally:
            cursor.close()
    
    def get_property_types(self):
        cursor = self.conn.cursor(dictionary=True)
        try:
            cursor.execute("SELECT * FROM property_types ORDER BY name")
            return cursor.fetchall()
        except Error:
            return []
        finally:
            cursor.close()
    
    def get_payment_types(self):
        cursor = self.conn.cursor(dictionary=True)
        try:
            cursor.execute("SELECT * FROM payment_types ORDER BY code")
            return cursor.fetchall()
        except Error:
            return []
        finally:
            cursor.close()
    
    def get_payment_methods(self):
        cursor = self.conn.cursor(dictionary=True)
        try:
            cursor.execute("SELECT * FROM payment_methods ORDER BY name")
            return cursor.fetchall()
        except Error:
            return []
        finally:
            cursor.close()
    
    def get_bank_accounts(self):
        cursor = self.conn.cursor(dictionary=True)
        try:
            cursor.execute("SELECT * FROM bank_accounts WHERE is_active=1 ORDER BY bank_name")
            return cursor.fetchall()
        except Error:
            return []
        finally:
            cursor.close()
    
    def get_receipt(self, receipt_no):
        cursor = self.conn.cursor(dictionary=True)
        try:
            cursor.execute("""
                SELECT p.*, r.name, r.phone, r.email, 
                       pr.house_no, s.name as street,
                       pt.name as payment_type, pt.code as payment_code,
                       pm.name as payment_method
                FROM payments p
                JOIN residents r ON p.resident_id=r.id
                LEFT JOIN properties pr ON r.property_id=pr.id
                LEFT JOIN streets s ON pr.street_id=s.id
                LEFT JOIN payment_types pt ON p.payment_type_id=pt.id
                LEFT JOIN payment_methods pm ON p.payment_method_id=pm.id
                WHERE p.receipt_no=%s
            """, (receipt_no,))
            return cursor.fetchone()
        except Error:
            return None
        finally:
            cursor.close()

# PDF Generator - FIXED VERSION
def generate_pdf(receipt_data):
    """Generate PDF receipt with improved styling and None handling"""
    if not receipt_data:
        # Create a minimal error PDF
        pdf = FPDF()
        pdf.add_page()
        pdf.set_font("Arial", "B", 16)
        pdf.cell(0, 10, "Receipt Not Found", ln=True, align="C")
        pdf.set_font("Arial", "", 12)
        pdf.ln(10)
        pdf.cell(0, 10, "Unable to generate receipt. Data not found.", ln=True, align="C")
        output = pdf.output(dest='S')
        # Convert to bytes if it's a string, otherwise handle as bytearray
        if isinstance(output, str):
            return output.encode('latin-1')
        elif isinstance(output, bytearray):
            return bytes(output)
        return output
    
    pdf = FPDF()
    pdf.add_page()
    
    # Header with green background
    pdf.set_fill_color(16, 185, 129)  # Green color
    pdf.rect(0, 0, 210, 40, 'F')
    
    # Estate name
    pdf.set_font("Arial", "B", 18)
    pdf.set_text_color(255, 255, 255)  # White text
    pdf.cell(0, 15, "SUNSHINE ESTATE", ln=True, align="C")
    pdf.set_font("Arial", "", 11)
    pdf.cell(0, 8, "Estate Management System", ln=True, align="C")
    pdf.cell(0, 8, "Payment Receipt", ln=True, align="C")
    
    # Reset text color
    pdf.set_text_color(0, 0, 0)
    pdf.ln(5)
    
    # Receipt number box with green background
    pdf.set_fill_color(16, 185, 129)  # Green
    pdf.set_text_color(255, 255, 255)  # White text
    pdf.set_font("Arial", "B", 11)
    receipt_no = receipt_data.get('receipt_no', 'N/A')
    pdf.cell(0, 8, f"   RECEIPT NO: {receipt_no}", ln=True, fill=True)
    
    # Reset colors
    pdf.set_text_color(0, 0, 0)
    pdf.set_font("Arial", "", 10)
    pdf.ln(5)
    
    # Date and Service Year in two columns - handle None dates
    col_width = 95
    receipt_date = receipt_data.get('receipt_issued_date')
    payment_date = receipt_data.get('payment_date')
    
    if receipt_date and hasattr(receipt_date, 'strftime'):
        pdf.cell(col_width, 6, f"Receipt Date: {receipt_date.strftime('%d/%m/%Y')}", border=0)
    else:
        pdf.cell(col_width, 6, f"Receipt Date: N/A", border=0)
    
    if payment_date and hasattr(payment_date, 'strftime'):
        pdf.cell(col_width, 6, f"Payment Date: {payment_date.strftime('%d/%m/%Y')}", ln=True, border=0)
    else:
        pdf.cell(col_width, 6, f"Payment Date: N/A", ln=True, border=0)
    
    service_year = receipt_data.get('service_year', 'N/A')
    pdf.cell(0, 6, f"Service Year: {service_year}", ln=True)
    pdf.ln(5)
    
    # Resident info box
    pdf.set_fill_color(248, 250, 252)  # Light gray background
    pdf.set_font("Arial", "B", 10)
    pdf.cell(0, 7, "  RESIDENT INFORMATION", ln=True, fill=True, border=0)
    pdf.set_font("Arial", "", 10)
    
    pdf.cell(45, 6, "Name:", border=0)
    pdf.set_font("Arial", "B", 10)
    name = receipt_data.get('name', 'N/A')
    pdf.cell(0, 6, name, ln=True, border=0)
    pdf.set_font("Arial", "", 10)
    
    pdf.cell(45, 6, "Phone:", border=0)
    phone = receipt_data.get('phone', 'N/A')
    pdf.cell(0, 6, phone, ln=True, border=0)
    
    email = receipt_data.get('email')
    if email:
        pdf.cell(45, 6, "Email:", border=0)
        pdf.cell(0, 6, email, ln=True, border=0)
    
    house_no = receipt_data.get('house_no')
    if house_no:
        pdf.cell(45, 6, "Property:", border=0)
        street = receipt_data.get('street', 'N/A')
        pdf.cell(0, 6, f"{house_no}, {street}", ln=True, border=0)
    
    pdf.ln(5)
    
    # Payment details box
    pdf.set_fill_color(248, 250, 252)
    pdf.set_font("Arial", "B", 10)
    pdf.cell(0, 7, "  PAYMENT DETAILS", ln=True, fill=True, border=0)
    pdf.set_font("Arial", "", 10)
    
    payment_code = receipt_data.get('payment_code', 'N/A')
    payment_type = receipt_data.get('payment_type', 'N/A')
    pdf.cell(45, 6, "Payment Type:", border=0)
    pdf.cell(0, 6, f"{payment_code} - {payment_type}", ln=True, border=0)
    
    payment_method = receipt_data.get('payment_method', 'N/A')
    pdf.cell(45, 6, "Payment Method:", border=0)
    pdf.cell(0, 6, payment_method, ln=True, border=0)
    
    pdf.ln(3)
    
    # Amount summary with borders
    pdf.set_draw_color(16, 185, 129)  # Green border
    pdf.set_line_width(0.5)
    
    # Header row
    pdf.set_fill_color(16, 185, 129)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Arial", "B", 10)
    pdf.cell(100, 8, "Description", border=1, fill=True)
    pdf.cell(90, 8, "Amount", ln=True, border=1, fill=True, align="R")
    
    # Reset for data rows
    pdf.set_text_color(0, 0, 0)
    pdf.set_font("Arial", "", 10)
    pdf.set_fill_color(255, 255, 255)
    
    amount_due = receipt_data.get('amount_due', 0)
    pdf.cell(100, 7, "Amount Due", border=1)
    pdf.cell(90, 7, format_currency_pdf(amount_due), ln=True, border=1, align="R")
    
    amount_paid = receipt_data.get('amount_paid', 0)
    pdf.cell(100, 7, "Amount Paid", border=1)
    pdf.set_font("Arial", "B", 10)
    pdf.cell(90, 7, format_currency_pdf(amount_paid), ln=True, border=1, align="R")
    pdf.set_font("Arial", "", 10)
    
    # Balance row with background
    balance_due = receipt_data.get('balance_due', 0)
    if balance_due > 0:
        pdf.set_fill_color(254, 226, 226)  # Light red for balance
    else:
        pdf.set_fill_color(220, 252, 231)  # Light green for cleared
    
    pdf.set_font("Arial", "B", 10)
    pdf.cell(100, 8, "Balance Due", border=1, fill=True)
    pdf.cell(90, 8, format_currency_pdf(balance_due), ln=True, border=1, fill=True, align="R")
    
    pdf.ln(10)
    
    # Footer note
    pdf.set_font("Arial", "I", 9)
    pdf.set_text_color(100, 100, 100)
    pdf.multi_cell(0, 5, "Thank you for your payment. Please keep this receipt for your records.\nFor inquiries, contact the Estate Management Office.")
    
    pdf.ln(5)
    
    # Signature line
    pdf.set_draw_color(0, 0, 0)
    pdf.line(20, pdf.get_y() + 10, 90, pdf.get_y() + 10)
    pdf.ln(12)
    pdf.set_font("Arial", "", 9)
    pdf.cell(70, 5, "Authorized Signature", align="C")
    
    try:
        output = pdf.output(dest='S')
        # Convert to bytes if it's a string, otherwise handle as bytearray
        if isinstance(output, str):
            return output.encode('latin-1')
        elif isinstance(output, bytearray):
            return bytes(output)
        return output
    except Exception as e:
        # If PDF generation fails, create a simple error PDF
        pdf2 = FPDF()
        pdf2.add_page()
        pdf2.set_font("Arial", "B", 14)
        pdf2.cell(0, 10, "Error Generating Receipt", ln=True)
        pdf2.set_font("Arial", "", 10)
        pdf2.cell(0, 10, f"Error: {str(e)}", ln=True)
        output2 = pdf2.output(dest='S')
        if isinstance(output2, str):
            return output2.encode('latin-1')
        elif isinstance(output2, bytearray):
            return bytes(output2)
        return output2

# Email Manager
class EmailManager:
    def __init__(self):
        self.sender = st.session_state.get('email_sender', '')
        self.password = st.session_state.get('email_password', '')
    
    def save_config(self, email, password):
        st.session_state['email_sender'] = email
        st.session_state['email_password'] = password
        self.sender = email
        self.password = password
    
    def send(self, recipient, name, receipt_data, pdf_bytes, receipt_no):
        if not self.sender or not self.password:
            return False, "Email not configured"
        
        try:
            msg = MIMEMultipart()
            msg['From'] = self.sender
            msg['To'] = recipient
            msg['Subject'] = f"Payment Receipt - {receipt_no}"
            
            body = f"""
Dear {name},

Thank you for your payment to Sunshine Estate.

Please find attached your payment receipt.

Receipt Number: {receipt_no}
Amount Paid: {format_currency(receipt_data['amount_paid'])}
Payment Date: {receipt_data['payment_date'].strftime('%d/%m/%Y')}
Service Year: {receipt_data['service_year']}

Best regards,
Sunshine Estate Management
            """
            
            msg.attach(MIMEText(body, 'plain'))
            
            attachment = MIMEBase('application', 'pdf')
            attachment.set_payload(pdf_bytes)
            encoders.encode_base64(attachment)
            attachment.add_header('Content-Disposition', f'attachment; filename="{receipt_no}.pdf"')
            msg.attach(attachment)
            
            with smtplib.SMTP_SSL('smtp.gmail.com', 465) as server:
                server.login(self.sender, self.password)
                server.send_message(msg)
            
            return True, "Email sent successfully"
        except Exception as e:
            return False, f"Email error: {str(e)}"

# Main Application
def main():
    # Custom CSS
    st.markdown("""
    <style>
        .main-header {
            background: linear-gradient(90deg, #059669 0%, #10b981 100%);
            padding: 20px;
            border-radius: 10px;
            margin-bottom: 30px;
            color: white;
            text-align: center;
        }
        .stat-card {
            background: white;
            padding: 20px;
            border-radius: 10px;
            box-shadow: 0 2px 4px rgba(0,0,0,0.1);
            border-left: 4px solid #10b981;
        }
        .payment-history {
            background: #f0fdf4;
            padding: 15px;
            border-radius: 8px;
            margin: 10px 0;
            border-left: 3px solid #10b981;
        }
        .year-badge {
            background: #10b981;
            color: white;
            padding: 5px 15px;
            border-radius: 20px;
            font-weight: bold;
            display: inline-block;
            margin-bottom: 10px;
        }
        .stButton>button {
            background-color: #10b981;
            color: white;
            border: none;
        }
        .stButton>button:hover {
            background-color: #059669;
            color: white;
        }
        [data-testid="stSidebar"] {
            background-color: #f0fdf4;
        }
    </style>
    """, unsafe_allow_html=True)
    
    # Initialize
    estate = EstateManager()
    email_manager = EmailManager()
    
    if not estate.conn:
        st.error("⚠️ Database connection failed. Please check your MySQL configuration.")
        return
    
    # Initialize session state
    if 'edit_mode' not in st.session_state:
        st.session_state.edit_mode = {}
    
    # Sidebar Navigation
    st.sidebar.title("🏠 Sunshine Estate")
    st.sidebar.markdown("---")
    
    selected = st.sidebar.radio("Navigation", [
        "🏠 Dashboard",
        "🏘️ Properties",
        "👥 Residents",
        "💰 Payments",
        "📧 Email Receipts",
        "📤 Upload Data"
    ])
    
    st.sidebar.markdown("---")
    st.sidebar.info("💡 **Tip**: Upload Excel files with payment history by year")
    
    # Dashboard
    if selected == "🏠 Dashboard":
        st.markdown('<div class="main-header"><h1>🏠 Estate Dashboard</h1></div>', unsafe_allow_html=True)
        
        stats = estate.get_stats()
        
        col1, col2, col3, col4 = st.columns(4)
        
        with col1:
            st.markdown('<div class="stat-card">', unsafe_allow_html=True)
            st.metric("Properties", stats['props'])
            st.markdown('</div>', unsafe_allow_html=True)
        
        with col2:
            st.markdown('<div class="stat-card">', unsafe_allow_html=True)
            st.metric("Active Residents", stats['residents'])
            st.markdown('</div>', unsafe_allow_html=True)
        
        with col3:
            st.markdown('<div class="stat-card">', unsafe_allow_html=True)
            st.metric("Monthly Collection", format_currency(stats['monthly']))
            st.markdown('</div>', unsafe_allow_html=True)
        
        with col4:
            st.markdown('<div class="stat-card">', unsafe_allow_html=True)
            st.metric("Outstanding", format_currency(stats['outstanding']))
            st.markdown('</div>', unsafe_allow_html=True)
        
        st.markdown("---")
        
        # Filters Section
        st.subheader("🔍 Filter Residents")
        col_f1, col_f2, col_f3, col_f4, col_f5 = st.columns(5)
        
        with col_f1:
            filter_status = st.selectbox("Status", ["Active Only", "All Residents", "Inactive Only"])
        
        with col_f2:
            filter_payment_status = st.selectbox("Payment Status", 
                ["All", "Fully Paid", "Partial Payment", "No Payment", "Outstanding"])
        
        with col_f3:
            filter_year = st.selectbox("Service Year", 
                ["All"] + list(range(datetime.now().year, datetime.now().year - 5, -1)))
        
        with col_f4:
            filter_occupancy = st.selectbox("Occupancy Type", 
                ["All", "RESIDENT", "LANDLORD", "TENANT", "UNCOMPLETED", "UNDEVELOPED"])
        
        with col_f5:
            streets = estate.get_streets()
            street_options = ["All"] + [s['name'] for s in streets]
            filter_street = st.selectbox("Street", street_options)
        
        # Get filtered residents
        filtered_residents = estate.get_filtered_residents(
            filter_payment_status, filter_year, filter_occupancy, filter_street, filter_status
        )
        
        if filtered_residents:
            st.success(f"Found **{len(filtered_residents)}** resident(s) matching filters")
            
            # Display filtered residents in a table
            st.markdown("---")
            st.subheader("📊 Filtered Residents")
            
            # Create DataFrame for better display
            display_data = []
            for r in filtered_residents:
                # Add status indicator
                status_icon = "🟢 Active" if r.get('is_active', 1) == 1 else "🔴 Inactive"
                
                display_data.append({
                    'Status': status_icon,
                    'Name': r['name'],
                    'Phone': r.get('phone', 'N/A'),
                    'Property': f"{r.get('house_no', 'N/A')}, {r.get('street', 'N/A')}",
                    'Occupancy': r.get('occupancy_type', 'N/A'),
                    'Total Paid': format_currency(r.get('total_paid', 0)),
                    'Balance': format_currency(r.get('balance', 0)),
                    'Payment': r.get('payment_status', 'N/A')
                })
            
            df_display = pd.DataFrame(display_data)
            st.dataframe(df_display, use_container_width=True, hide_index=True)
            
            # Export option
            csv = df_display.to_csv(index=False)
            st.download_button(
                label="📥 Download as CSV",
                data=csv,
                file_name=f"residents_filtered_{datetime.now().strftime('%Y%m%d')}.csv",
                mime="text/csv"
            )
        else:
            st.info("No residents match the selected filters")
        
        st.markdown("---")
        
        if stats['recent']:
            st.subheader("Recent Payments")
            for payment in stats['recent']:
                with st.container():
                    col1, col2, col3, col4, col5 = st.columns([3, 2, 1, 1, 1])
                    with col1:
                        st.write(f"**{payment['name']}** - {payment.get('payment_type', 'N/A')}")
                    with col2:
                        st.write(format_currency(payment['amount_paid']))
                    with col3:
                        st.write(f"Year: {payment['service_year']}")
                    with col4:
                        st.write(payment['payment_date'].strftime('%d/%m/%Y'))
                    with col5:
                        st.markdown(f'<span style="background-color: #10b981; color: white; padding: 4px 8px; border-radius: 4px; font-size: 11px; font-weight: bold;">{payment.get("receipt_no", "N/A")}</span>', unsafe_allow_html=True)
    
    # Properties Section - WITH RESIDENT NAMES
    elif selected == "🏘️ Properties":
        st.markdown('<div class="main-header"><h1>🏘️ Property Management</h1></div>', unsafe_allow_html=True)
        
        tab1, tab2 = st.tabs(["📋 View All", "➕ Add New"])
        
        with tab1:
            properties = estate.get_properties()
            if properties:
                # Group by street
                streets_dict = {}
                for prop in properties:
                    street_key = prop['street']
                    if street_key not in streets_dict:
                        streets_dict[street_key] = []
                    streets_dict[street_key].append(prop)
                
                for street, props in streets_dict.items():
                    with st.expander(f"📍 {street} ({len(props)} properties)"):
                        for prop in props:
                            resident_display = prop.get('residents', 'Vacant') if prop.get('residents') else 'Vacant'
                            
                            col1, col2, col3 = st.columns([2, 2, 1])
                            with col1:
                                st.write(f"**House {prop['house_no']}**")
                                st.caption(f"Residents: {resident_display}")
                            with col2:
                                st.write(f"{prop['type']} - {prop['status']}")
                            with col3:
                                status_color = "🟢" if prop['status'] == 'Occupied' else "⚪"
                                st.write(status_color)
                                
                                # Edit and Delete buttons
                                if st.session_state.edit_mode.get(f"prop_{prop['id']}", False):
                                    if st.button("❌ Cancel", key=f"cancel_edit_{prop['id']}", use_container_width=True):
                                        st.session_state.edit_mode[f"prop_{prop['id']}"] = False
                                        st.rerun()
                                else:
                                    if st.button("✏️ Edit", key=f"edit_{prop['id']}", use_container_width=True):
                                        st.session_state.edit_mode[f"prop_{prop['id']}"] = True
                                        st.rerun()
                                    
                                    if st.button("🗑️ Delete", key=f"delete_{prop['id']}", use_container_width=True):
                                        # First check what's preventing deletion
                                        deletion_info = estate.get_property_deletion_info(prop['id'])
                                        
                                        if deletion_info and not deletion_info['can_delete']:
                                            # Show detailed info about what's blocking deletion
                                            reasons = ", ".join(deletion_info['reasons'])
                                            st.error(f"❌ Cannot delete this property. It has: {reasons}")
                                            st.info("💡 To delete this property:\n"
                                                   "1. Delete all payment records\n"
                                                   "2. Delete or deactivate all residents\n"
                                                   "3. Then try deleting the property again")
                                        else:
                                            # Attempt deletion
                                            success, msg = estate.delete_property(prop['id'])
                                            if success:
                                                st.success(msg)
                                                st.rerun()
                                            else:
                                                st.error(msg)
                            
                            # Edit form
                            if st.session_state.edit_mode.get(f"prop_{prop['id']}", False):
                                with st.form(f"edit_form_{prop['id']}"):
                                    st.subheader("Edit Property")
                                    
                                    all_streets = estate.get_streets()
                                    all_types = estate.get_property_types()
                                    
                                    # Handle empty data gracefully
                                    street_map = {s['id']: s['name'] for s in all_streets} if all_streets else {}
                                    street_options = list(street_map.values()) if street_map else ["No streets available"]
                                    current_idx = street_options.index(prop['street']) if prop['street'] in street_options else 0
                                    
                                    new_house = st.text_input("House Number", prop['house_no'])
                                    new_street_name = st.selectbox("Street", street_options, index=current_idx)
                                    new_street_id = next((k for k, v in street_map.items() if v == new_street_name), None) if street_map else None
                                    
                                    type_names = [t['name'] for t in all_types] if all_types else ["No types available"]
                                    type_idx = type_names.index(prop['type']) if prop['type'] in type_names else 0
                                    new_type_name = st.selectbox("Type", type_names, index=type_idx)
                                    new_type_id = next((t['id'] for t in all_types if t['name'] == new_type_name), None) if all_types else None
                                    
                                    # Handle status - default to Vacant if status is not recognized
                                    status_options = ["Vacant", "Occupied"]
                                    try:
                                        status_index = status_options.index(prop['status'])
                                    except (ValueError, KeyError):
                                        status_index = 0  # Default to Vacant
                                    new_status = st.selectbox("Status", status_options, index=status_index)
                                    
                                    if st.form_submit_button("💾 Save Changes"):
                                        if not all_streets or new_street_id is None:
                                            st.error("Invalid street selection. Please ensure streets are set up correctly.")
                                        elif not all_types or new_type_id is None:
                                            st.error("Invalid property type selection. Please ensure property types are set up correctly.")
                                        else:
                                            success, msg = estate.update_property(prop['id'], new_house, new_street_id, new_type_id, new_status)
                                            if success:
                                                st.success(msg)
                                                st.session_state.edit_mode[f"prop_{prop['id']}"] = False
                                                st.rerun()
                                            else:
                                                st.error(msg)
            else:
                st.info("No properties registered yet.")
        
        with tab2:
            all_streets = estate.get_streets()
            all_types = estate.get_property_types()
            
            with st.form("add_property_form"):
                st.subheader("Add New Property")
                
                # Show warnings but still allow form to work
                if not all_streets:
                    st.warning("⚠️ No streets found. You may need to add streets first.")
                if not all_types:
                    st.warning("⚠️ No property types found. You may need to add property types first.")
                
                house_no = st.text_input("House Number *")
                
                # Handle empty streets gracefully
                street_map = {s['id']: s['name'] for s in all_streets} if all_streets else {}
                street_options = list(street_map.values()) if street_map else ["No streets available"]
                street_name = st.selectbox("Street *", street_options)
                street_id = next((k for k, v in street_map.items() if v == street_name), None) if street_map else None
                
                # Handle empty types gracefully
                type_options = [t['name'] for t in all_types] if all_types else ["No types available"]
                prop_type = st.selectbox("Property Type *", type_options)
                type_id = next((t['id'] for t in all_types if t['name'] == prop_type), None) if all_types else None
                
                status = st.selectbox("Status", ["Vacant", "Occupied"])
                
                if st.form_submit_button("➕ Add Property"):
                    if not house_no:
                        st.error("House number is required!")
                    elif not all_streets or street_id is None:
                        st.error("Please add streets first, or select a valid street.")
                    elif not all_types or type_id is None:
                        st.error("Please add property types first, or select a valid type.")
                    else:
                        success, msg = estate.add_property(house_no, street_id, type_id, status)
                        if success:
                            st.success(msg)
                            st.rerun()
                        else:
                            st.error(msg)
    
    # Residents Section - COMPLETE WITH PAYMENT HISTORY
    elif selected == "👥 Residents":
        st.markdown('<div class="main-header"><h1>👥 Resident Management</h1></div>', unsafe_allow_html=True)
        
        tab1, tab2 = st.tabs(["📋 View All", "➕ Add New"])
        
        with tab1:
            # Add status filter
            col_filter1, col_filter2 = st.columns([1, 3])
            with col_filter1:
                status_filter_residents = st.selectbox(
                    "Show", 
                    ["Active Only", "All Residents", "Inactive Only"],
                    key="resident_status_filter"
                )
            with col_filter2:
                search_filter = st.text_input("🔍 Search residents", placeholder="Enter name, phone, or street...")
            
            # Get residents based on status filter
            if status_filter_residents == "Active Only":
                residents = estate.get_residents()  # Default gets active only
            elif status_filter_residents == "Inactive Only":
                residents = estate.get_residents(include_inactive_only=True)
            else:  # All Residents
                residents = estate.get_residents(include_all=True)
            
            if residents:
                if search_filter:
                    residents = [r for r in residents if 
                               search_filter.lower() in r['name'].lower() or 
                               search_filter.lower() in (r.get('phone') or '').lower() or
                               search_filter.lower() in (r.get('street') or '').lower()]
                
                # Show count with status breakdown
                active_count = sum(1 for r in residents if r.get('is_active', 1) == 1)
                inactive_count = len(residents) - active_count
                st.info(f"Showing {len(residents)} resident(s) - 🟢 {active_count} Active, 🔴 {inactive_count} Inactive")
                
                for resident in residents:
                    balance_color = "#ef4444" if resident.get('current_balance', 0) > 0 else "#10b981"
                    is_active = resident.get('is_active', 1) == 1
                    status_badge = "🟢 ACTIVE" if is_active else "🔴 INACTIVE"
                    
                    with st.expander(f"{status_badge} | 👤 {resident['name']} - {resident.get('house_no', 'N/A')}, {resident.get('street', 'N/A')}"):
                        col1, col2 = st.columns([2, 1])
                        
                        with col1:
                            st.write(f"**Phone:** {resident['phone'] or 'Not provided'}")
                            st.write(f"**Email:** {resident.get('email', 'Not provided')}")
                            st.write(f"**Occupancy:** {resident.get('occupancy_type', 'N/A')}")
                            st.write(f"**Join Date:** {resident.get('join_date', 'N/A')}")
                            st.write(f"**Status:** {status_badge}")
                            st.markdown(f"**Current Balance:** <span style='color: {balance_color}; font-weight: bold;'>{format_currency(resident.get('current_balance', 0))}</span>", unsafe_allow_html=True)
                        
                        with col2:
                            if is_active:
                                # Active resident buttons
                                if st.button("💰 Add Payment", key=f"pay_{resident['id']}"):
                                    st.session_state['selected_resident_for_payment'] = resident['id']
                                    st.rerun()
                                
                                if st.button("✏️ Edit", key=f"edit_res_{resident['id']}"):
                                    st.session_state.edit_mode[f"res_{resident['id']}"] = True
                                    st.rerun()
                                
                                # Show current balance if exists
                                current_bal = resident.get('current_balance', 0)
                                
                                if current_bal > 0:
                                    st.warning(f"⚠️ Outstanding: {format_currency(current_bal)}")
                                    clear_balance = st.checkbox(
                                        "Clear balance on deactivate", 
                                        key=f"clear_bal_{resident['id']}",
                                        help="Check this to automatically delete the balance record when deactivating"
                                    )
                                    
                                    if st.button("🗑️ Deactivate", key=f"delete_res_{resident['id']}"):
                                        success, msg = estate.delete_resident(resident['id'], force_delete=clear_balance)
                                        if success:
                                            st.success(msg)
                                            st.rerun()
                                        else:
                                            st.error(msg)
                                            if "outstanding balance" in msg.lower():
                                                st.info("💡 Tip: Check 'Clear balance on deactivate' above to remove the balance record")
                                else:
                                    if st.button("🗑️ Deactivate", key=f"delete_res_{resident['id']}"):
                                        success, msg = estate.delete_resident(resident['id'])
                                        if success:
                                            st.success(msg)
                                            st.rerun()
                                        else:
                                            st.error(msg)
                            else:
                                # Inactive resident button
                                if st.button("♻️ Reactivate", key=f"reactivate_{resident['id']}", type="primary"):
                                    success, msg = estate.reactivate_resident(resident['id'])
                                    if success:
                                        st.success(msg)
                                        st.rerun()
                                    else:
                                        st.error(msg)
                        
                        # Edit form for resident
                        if st.session_state.edit_mode.get(f"res_{resident['id']}", False):
                            with st.form(f"edit_resident_form_{resident['id']}"):
                                st.subheader("Edit Resident")
                                
                                new_name = st.text_input("Name", value=resident['name'])
                                new_phone = st.text_input("Phone", value=resident.get('phone', ''))
                                new_email = st.text_input("Email", value=resident.get('email', ''))
                                
                                all_properties = estate.get_properties()
                                prop_options = [f"{p['house_no']}, {p['street']}" for p in all_properties]
                                current_prop = f"{resident.get('house_no', 'N/A')}, {resident.get('street', 'N/A')}"
                                prop_idx = prop_options.index(current_prop) if current_prop in prop_options else 0
                                new_property_str = st.selectbox("Property", prop_options, index=prop_idx)
                                new_property_id = all_properties[prop_options.index(new_property_str)]['id']
                                
                                occupancy_options = ["Owner", "Tenant", "Landlord"]
                                current_occ = resident.get('occupancy_type', 'Tenant')
                                occ_idx = occupancy_options.index(current_occ) if current_occ in occupancy_options else 1
                                new_occupancy = st.selectbox("Occupancy Type", occupancy_options, index=occ_idx)
                                
                                col_a, col_b = st.columns(2)
                                with col_a:
                                    if st.form_submit_button("💾 Save Changes"):
                                        success, msg = estate.update_resident(resident['id'], new_name, new_property_id, new_phone, new_email, new_occupancy)
                                        if success:
                                            st.success(msg)
                                            st.session_state.edit_mode[f"res_{resident['id']}"] = False
                                            st.rerun()
                                        else:
                                            st.error(msg)
                                with col_b:
                                    if st.form_submit_button("❌ Cancel"):
                                        st.session_state.edit_mode[f"res_{resident['id']}"] = False
                                        st.rerun()
                        
                        # Payment History by Year
                        st.markdown("---")
                        st.subheader("📊 Payment History by Year")
                        
                        payment_history = estate.get_resident_payment_history(resident['id'])
                        
                        if payment_history:
                            for year in sorted(payment_history.keys(), reverse=True):
                                info = payment_history[year]
                                
                                with st.container():
                                    st.markdown(f'<div class="payment-history">', unsafe_allow_html=True)
                                    st.markdown(f'<span class="year-badge">📅 {year}</span>', unsafe_allow_html=True)
                                    
                                    col_a, col_b, col_c, col_d = st.columns(4)
                                    with col_a:
                                        st.metric("Payments", f"{info['payment_count']}")
                                    with col_b:
                                        st.metric("Total Paid", format_currency(info['total_paid']))
                                    with col_c:
                                        st.metric("Total Due", format_currency(info['total_due']))
                                    with col_d:
                                        balance_val = info['balance']
                                        balance_indicator = "🔴" if balance_val > 0 else "🟢"
                                        st.metric(f"{balance_indicator} Balance", format_currency(balance_val))
                                    
                                    if info['outstanding_brought_forward'] > 0:
                                        st.caption(f"⬆️ Outstanding brought forward: {format_currency(info['outstanding_brought_forward'])}")
                                    
                                    if info['last_payment_date']:
                                        st.caption(f"Last payment: {info['last_payment_date'].strftime('%d/%m/%Y')}")
                                    
                                    st.markdown('</div>', unsafe_allow_html=True)
                            
                            # Carry forward option
                            st.markdown("---")
                            if payment_history:
                                latest_year = max(payment_history.keys())
                                if payment_history[latest_year]['balance'] > 0:
                                    col_cf1, col_cf2 = st.columns([3, 1])
                                    with col_cf1:
                                        st.info(f"Outstanding balance for {latest_year}: {format_currency(payment_history[latest_year]['balance'])}")
                                    with col_cf2:
                                        if st.button(f"Carry to {latest_year + 1}", key=f"cf_{resident['id']}"):
                                            success, msg = estate.carry_forward_outstanding(resident['id'], latest_year, latest_year + 1)
                                            if success:
                                                st.success(msg)
                                                st.rerun()
                                            else:
                                                st.warning(msg)
                        else:
                            st.info("No payment history available")
            else:
                if status_filter_residents == "Inactive Only":
                    st.info("No inactive residents found. All residents are active!")
                elif status_filter_residents == "All Residents":
                    st.warning("No residents in the database. Add your first resident in the 'Add New' tab.")
                else:
                    st.warning("No active residents yet. Try changing the filter to 'All Residents' to see if there are inactive residents.")
        
        with tab2:
            with st.form("add_resident_form"):
                st.subheader("Add New Resident")
                
                props = estate.get_properties()
                if not props:
                    st.warning("⚠️ No properties found. You may need to add properties first.")
                
                col1, col2 = st.columns(2)
                
                with col1:
                    name = st.text_input("Full Name *")
                    phone = st.text_input("Phone *", placeholder="08012345678")
                    email = st.text_input("Email (Optional)")
                
                with col2:
                    occupancy_types = ['LANDLORD', 'RESIDENT', 'TENANT', 'UNOCCUPIED', 'UNCOMPLETED', 'UNDEVELOPED']
                    occupancy_type = st.selectbox("Occupancy Type *", occupancy_types, index=2)
                    join_date = st.date_input("Join Date", date.today())
                    
                    # Handle empty properties gracefully
                    prop_options = [f"{p['house_no']} - {p['street']}" for p in props] if props else ["No properties available"]
                    property_selection = st.selectbox("Select Property *", prop_options)
                
                if st.form_submit_button("➕ Add Resident"):
                    if not name or not phone:
                        st.error("Name and phone are required!")
                    elif not props:
                        st.error("Please add properties first before adding residents!")
                    elif property_selection == "No properties available":
                        st.error("Please add properties first!")
                    else:
                        property_id = next((p['id'] for p in props if f"{p['house_no']} - {p['street']}" == property_selection), None)
                        if property_id is None:
                            st.error("Selected property not found. Please refresh the page.")
                        else:
                            success, resident_id, msg = estate.add_resident(name, property_id, phone, email, occupancy_type, join_date)
                            if success:
                                st.success(f"✅ {msg}")
                                st.balloons()
                                st.rerun()
                            else:
                                st.error(msg)
    
    # Payments Section
    elif selected == "💰 Payments":
        st.markdown('<div class="main-header"><h1>💰 Payment Management</h1></div>', unsafe_allow_html=True)
        
        tab1, tab2 = st.tabs(["➕ Record Payment", "📋 View All Payments"])
        
        with tab1:
            search = st.text_input("🔍 Search Resident", placeholder="Enter name or phone...")
            
            if search:
                residents = estate.search_residents(search)
                
                if residents:
                    selected_resident = st.selectbox(
                        "Select Resident",
                        options=residents,
                        format_func=lambda r: f"{r['name']} - {r['phone']} - {r.get('house_no', 'N/A')}, {r.get('street', 'N/A')}"
                    )
                    
                    if selected_resident:
                        st.info(f"Current Balance: **{format_currency(selected_resident.get('balance', 0))}**")
                        
                        with st.form("payment_form"):
                            col1, col2 = st.columns(2)
                            
                            with col1:
                                amount_paid = st.number_input("Amount Paid *", min_value=0.0, step=1000.0)
                                payment_date = st.date_input("Payment Date *", value=datetime.now().date())
                                service_year = st.number_input("Service Year *", min_value=2020, max_value=2030, value=datetime.now().year)
                                
                                payment_types = estate.get_payment_types()
                                if payment_types:
                                    payment_type_id = st.selectbox("Payment Type", 
                                                                  options=[pt['id'] for pt in payment_types],
                                                                  format_func=lambda x: next((f"{pt['code']} - {pt['name']}" 
                                                                                           for pt in payment_types 
                                                                                           if pt['id']==x), "Unknown"))
                                else:
                                    st.warning("No payment types found")
                                    payment_type_id = None
                            
                            with col2:
                                payment_methods = estate.get_payment_methods()
                                if payment_methods:
                                    payment_method_id = st.selectbox("Payment Method",
                                                                    options=[pm['id'] for pm in payment_methods],
                                                                    format_func=lambda x: next((pm['name'] 
                                                                                             for pm in payment_methods 
                                                                                             if pm['id']==x), "Unknown"))
                                else:
                                    st.warning("No payment methods found")
                                    payment_method_id = None
                                
                                bank_accounts = estate.get_bank_accounts()
                                if bank_accounts:
                                    bank_account_id = st.selectbox("Bank Account",
                                                                  options=[ba['id'] for ba in bank_accounts],
                                                                  format_func=lambda x: next((f"{ba['bank_name']} - {ba['account_number']}" 
                                                                                           for ba in bank_accounts 
                                                                                           if ba['id']==x), "Unknown"))
                                else:
                                    st.warning("No bank accounts found")
                                    bank_account_id = None
                                
                                payment_description = st.text_area("Description", placeholder="Payment notes...")
                            
                            submitted = st.form_submit_button("💾 Record Payment", use_container_width=True, type="primary")
                            
                            if submitted:
                                if amount_paid > 0:
                                    success, receipt_no, msg = estate.add_payment(
                                        selected_resident['id'], selected_resident['property_id'],
                                        amount_paid, payment_date, service_year,
                                        payment_type_id, payment_method_id, bank_account_id,
                                        payment_description
                                    )
                                    
                                    if success:
                                        st.success(f"✅ {msg} - Receipt: **{receipt_no}**")
                                        
                                        # Generate and offer PDF download
                                        receipt_data = estate.get_receipt(receipt_no)
                                        if receipt_data:
                                            pdf_bytes = generate_pdf(receipt_data)
                                            st.download_button(
                                                "📥 Download Receipt",
                                                pdf_bytes,
                                                f"{receipt_no}.pdf",
                                                "application/pdf"
                                            )
                                        
                                        st.balloons()
                                        st.rerun()
                                    else:
                                        st.error(msg)
                                else:
                                    st.error("Amount must be greater than zero")
                else:
                    st.warning("No residents found")
        
        with tab2:
            st.subheader("All Payments")
            
            # Get all payments
            cursor = estate.conn.cursor(dictionary=True)
            try:
                cursor.execute("""
                    SELECT p.*, r.name as resident_name, r.phone,
                           pr.house_no, s.name as street,
                           pt.code as payment_code, pt.name as payment_type
                    FROM payments p
                    JOIN residents r ON p.resident_id = r.id
                    JOIN properties pr ON r.property_id = pr.id
                    JOIN streets s ON pr.street_id = s.id
                    LEFT JOIN payment_types pt ON p.payment_type_id = pt.id
                    ORDER BY p.payment_date DESC, p.id DESC
                """)
                all_payments = cursor.fetchall()
            finally:
                cursor.close()
            
            if all_payments:
                search_payment = st.text_input("🔍 Search payments", placeholder="Search by name, receipt, property...")
                
                filtered_payments = all_payments
                if search_payment:
                    filtered_payments = [p for p in all_payments if 
                                       search_payment.lower() in p.get('resident_name', '').lower() or
                                       search_payment.lower() in p.get('receipt_no', '').lower() or
                                       search_payment.lower() in f"{p.get('house_no', '')} {p.get('street', '')}".lower()]
                
                st.info(f"Showing {len(filtered_payments)} payment(s)")
                
                for payment in filtered_payments:
                    with st.expander(f"🧾 {payment['receipt_no']} - {payment.get('resident_name', 'N/A')} - {format_currency(payment['amount_paid'])}"):
                        col1, col2, col3 = st.columns([2, 1, 1])
                        
                        with col1:
                            st.write(f"**Resident:** {payment.get('resident_name', 'N/A')}")
                            st.write(f"**Phone:** {payment.get('phone', 'N/A')}")
                            st.write(f"**Property:** {payment.get('house_no', 'N/A')}, {payment.get('street', 'N/A')}")
                            st.write(f"**Payment Type:** {payment.get('payment_code', 'N/A')} - {payment.get('payment_type', 'N/A')}")
                            st.write(f"**Amount:** {format_currency(payment['amount_paid'])}")
                            st.write(f"**Balance Due:** {format_currency(payment.get('balance_due', 0))}")
                            st.write(f"**Service Year:** {payment.get('service_year', 'N/A')}")
                            st.write(f"**Date:** {payment['payment_date'].strftime('%d/%m/%Y')}")
                        
                        with col2:
                            # Download receipt
                            receipt_data = estate.get_receipt(payment['receipt_no'])
                            if receipt_data:
                                pdf_bytes = generate_pdf(receipt_data)
                                st.download_button(
                                    "📥 Download",
                                    pdf_bytes,
                                    f"{payment['receipt_no']}.pdf",
                                    "application/pdf",
                                    key=f"download_{payment['id']}",
                                    use_container_width=True
                                )
                        
                        with col3:
                            # Delete payment
                            if st.button("🗑️ Delete", key=f"delete_payment_{payment['id']}", use_container_width=True):
                                success, msg = estate.delete_payment(payment['id'])
                                if success:
                                    st.success(msg)
                                    st.rerun()
                                else:
                                    st.error(msg)
            else:
                st.info("No payments recorded yet.")
    
    # Email Receipts
    elif selected == "📧 Email Receipts":
        st.markdown('<div class="main-header"><h1>📧 Email Receipt Manager</h1></div>', unsafe_allow_html=True)
        
        tab1, tab2 = st.tabs(["🔍 Search & Send", "⚙️ Email Settings"])
        
        with tab1:
            st.subheader("Search Resident")
            search = st.text_input("Enter name, phone, or email", placeholder="Search...")
            
            if search:
                residents = estate.search_residents(search)
                if residents:
                    st.success(f"Found **{len(residents)}** resident(s)")
                    
                    for r in residents:
                        balance_color = "#ef4444" if r.get('balance', 0) > 0 else "#10b981"
                        
                        with st.expander(f"👤 {r['name']} - {r['phone']}"):
                            col1, col2 = st.columns([2, 1])
                            
                            with col1:
                                st.write(f"**Email:** {r.get('email', '❌ No email on file')}")
                                st.write(f"**Property:** {r.get('house_no', 'N/A')}, {r.get('street', 'N/A')}")
                                st.markdown(f"**Current Balance:** <span style='color: {balance_color}; font-weight: bold;'>{format_currency(r.get('balance', 0))}</span>", unsafe_allow_html=True)
                            
                            payments = estate.get_resident_payments(r['id'])
                            
                            if payments:
                                st.markdown("---")
                                st.write("**Payment History:**")
                                for p in payments:
                                    col_a, col_b, col_c = st.columns([2, 1, 1])
                                    with col_a:
                                        st.markdown(f'<span style="background-color: #10b981; color: white; padding: 3px 8px; border-radius: 4px; font-size: 11px; font-weight: bold;">{p["receipt_no"]}</span> {p.get("payment_type", "N/A")} ({p["service_year"]})', unsafe_allow_html=True)
                                    with col_b:
                                        st.text(f"{format_currency(p['amount_paid'])} - {p['payment_date'].strftime('%d/%m/%Y')}")
                                    with col_c:
                                        if r.get('email'):
                                            if st.button("📧 Send", key=f"send_{p['receipt_no']}"):
                                                receipt_data = estate.get_receipt(p['receipt_no'])
                                                if receipt_data:
                                                    pdf_bytes = generate_pdf(receipt_data)
                                                    success, msg = email_manager.send(r['email'], r['name'], 
                                                                                    receipt_data, pdf_bytes, p['receipt_no'])
                                                    if success:
                                                        st.success(msg)
                                                    else:
                                                        st.error(msg)
                                        else:
                                            st.info("No email")
                else:
                    st.warning("No residents found")
        
        with tab2:
            st.subheader("Configure Email Settings")
            st.info("💡 Use Gmail App Password for authentication.")
            
            with st.form("email_config_form"):
                col1, col2 = st.columns(2)
                with col1:
                    email = st.text_input("Sender Email Address", email_manager.sender, 
                                        placeholder="your-email@gmail.com")
                with col2:
                    password = st.text_input("Gmail App Password", type="password",
                                           placeholder="16-character app password")
                
                st.markdown("""
                **How to get Gmail App Password:**
                1. Go to Google Account settings
                2. Security → 2-Step Verification (enable)
                3. App passwords → Generate
                4. Copy and paste here
                """)
                
                submitted = st.form_submit_button("💾 Save Configuration", use_container_width=True)
                
                if submitted:
                    if email and password:
                        email_manager.save_config(email, password)
                        st.success("✅ Email configuration saved!")
                    else:
                        st.error("Both email and password are required!")
    
    # Upload Data
    elif selected == "📤 Upload Data":
        st.markdown('<div class="main-header"><h1>📤 Bulk Data Upload</h1></div>', unsafe_allow_html=True)
        
        st.info("""
        📋 **Upload Excel file with multiple sheets - each sheet maps to a database table!**
        
        **Supported Tables & Columns:**
        
        **📍 Streets**: name, No  
        **🏘️ Property Types**: name, charge_amount  
        **🏠 Properties**: house_no, street_id, type_id, status  
        **👥 Residents**: name, phone, email, property_id, occupancy_type, join_date  
        **💳 Payment Types**: code, name, description  
        **💰 Payment Methods**: name, description  
        **🏦 Bank Accounts**: bank_name, account_name, account_number, branch, is_active  
        **💵 Payments**: resident_id, amount_paid, service_year, payment_date, payment_type_id, payment_method_id, payment_description  
        **📊 Balances**: resident_id, year, total_due, total_paid, balance
        
        **How It Works:**
        - **Sheet Names**: Name your Excel sheets to match table names (e.g., "residents", "payments", "streets")
        - **CSV Files**: Will auto-detect table based on columns
        - **Missing Tables**: Will show warning if table doesn't exist in database
        - **Duplicates**: Automatically skipped with warnings
        - **All Changes**: Saved to database permanently
        """)
        
        col1, col2 = st.columns([2, 1])
        
        with col1:
            uploaded_file = st.file_uploader("Choose Excel or CSV file", type=['xlsx', 'xls', 'csv'])
            
            if uploaded_file:
                st.success(f"✅ File selected: **{uploaded_file.name}** ({uploaded_file.size:,} bytes)")
                
                try:
                    # Preview based on file type
                    file_name = uploaded_file.name.lower()
                    
                    if file_name.endswith(".xlsx"):
                        preview_df = pd.read_excel(uploaded_file, sheet_name=0, engine="openpyxl")
                        sheets = pd.read_excel(uploaded_file, sheet_name=None, engine="openpyxl")
                        st.info(f"📑 Found **{len(sheets)}** sheet(s): {', '.join(sheets.keys())}")
                    elif file_name.endswith(".xls"):
                        preview_df = pd.read_excel(uploaded_file, sheet_name=0, engine="xlrd")
                        sheets = pd.read_excel(uploaded_file, sheet_name=None, engine="xlrd")
                        st.info(f"📑 Found **{len(sheets)}** sheet(s): {', '.join(sheets.keys())}")
                    elif file_name.endswith(".csv"):
                        preview_df = pd.read_csv(uploaded_file)
                        st.info(f"📑 Single CSV file")
                    else:
                        st.error("Unsupported file format!")
                        preview_df = None
                    
                    if preview_df is not None:
                        st.write("**Preview (First Sheet):**")
                        st.dataframe(preview_df.head(10), use_container_width=True)
                        
                        uploaded_file.seek(0)
                        
                        if st.button("🚀 Upload & Process", use_container_width=True, type="primary"):
                            with st.spinner("Processing file..."):
                                results = estate.process_excel_upload(uploaded_file)
                                
                                # Display results with proper messages
                                if results['success'] > 0:
                                    st.success(f"✅ Successfully processed **{results['success']}** record(s)!")
                                    
                                    # Show which tables were updated
                                    if results.get('processed_tables'):
                                        st.write("**Tables Updated:**")
                                        for table, count in results['processed_tables'].items():
                                            st.write(f"- **{table}**: {count} records")
                                else:
                                    st.info("No new records were added.")
                                
                                if results['warnings']:
                                    with st.expander(f"⚠️ View {len(results['warnings'])} warning(s)"):
                                        for warning in results['warnings']:
                                            st.warning(warning)
                                
                                if results['errors']:
                                    with st.expander(f"❌ View {len(results['errors'])} error(s)"):
                                        for error in results['errors']:
                                            st.error(error)
                                
                                if results['success'] > 0:
                                    st.balloons()
                                    # Wait 2 seconds before rerun so user sees messages
                                    import time
                                    time.sleep(2)
                                    st.rerun()
                
                except Exception as e:
                    st.error(f"❌ Error reading file: {e}")
                    st.error(traceback.format_exc())
        
        with col2:
            st.markdown("""
            **Example Excel Structure:**
            
            **Sheet: "residents"**
            | name | phone | email | property_id |
            |------|-------|-------|-------------|
            | John Doe | 08012345678 | john@... | 1 |
            
            **Sheet: "payments"**
            | resident_id | amount_paid | service_year |
            |-------------|-------------|--------------|
            | 1 | 240000 | 2024 |
            
            **Sheet: "streets"**
            | name | No |
            |------|----|
            | Main Street | 1 |
            
            **Tips:**
            - Name Excel sheets after database tables
            - CSV files will auto-detect table
            - Missing optional columns will use defaults
            - System prevents duplicates automatically
            """)
    
    # Footer
    st.markdown("---")
    st.markdown("""
    <div style="text-align: center; color: #666; padding: 20px;">
        <p>🏠 <strong>Sunshine Estate Management System</strong> | Version 1.0 ULTIMATE | 
        Built with ❤️</p>
    </div>
    """, unsafe_allow_html=True)

if __name__ == "__main__":
    main()