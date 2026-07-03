"""
Professional Billing System with Beautiful Animated UI
Modern design with smooth animations and professional color scheme
"""
import sys
import random
import string
from datetime import datetime, timedelta
import os
import tempfile
import subprocess
import time
from fpdf import FPDF
from functools import partial
import json
import numpy as np
import pandas as pd
from openpyxl import Workbook
import logging
import threading
import core

try:
    import requests
except Exception:
    requests = None

# Configure logging
logging.basicConfig(level=logging.DEBUG, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# Simple translations dictionary used across the UI. Keep keys in English identifiers.
# This ensures update_language_ui() and other lookups don't fail if TRANSLATIONS
# was removed earlier during edits.
TRANSLATIONS = {
    'en': {
        'please_fill_all_item_fields': 'Please fill all item fields',
        'ai_detected_anomalies': 'AI detected anomalies',
        'anomaly_detection': 'Anomaly Detection',
        'no_items_to_remove': 'No items to remove',
        'customer': 'Customer',
        'purchaser': 'Purchaser',
        'white_bill': 'White Bill (Record in Excel)',
        'black_bill': 'Black Bill (Only Transaction)',
        'no_ai_suggestions': 'No AI suggestions',
        'no_items_to_save': 'No items to save',
        'please_enter_customer_party_name': 'Please enter customer/party name',
        'bill_saved': 'Bill Saved',
        'bill_recorded': 'Bill Recorded',
        'create_account': 'Create Account?',
        'print_preview_opened': 'Print preview opened',
        'no_items_to_print': 'No items to print',
        'bill_sent_to_printer': 'Bill sent to printer',
        'error': 'Error',
        'information': 'Information',
        'make_payment': 'Make Payment',
        'processing_payment_for': 'Processing payment for',
        'current_balance': 'Current Balance',
        'enter_payment_amount': 'Enter payment amount',
        'cancel': 'Cancel',
        'process_payment': 'Process Payment',
        'please_enter_payment_amount': 'Please enter payment amount',
        'payment_amount_must_be_greater_than_0': 'Payment amount must be greater than 0',
        'invalid_payment_amount': 'Invalid payment amount',
        'ai_generated_payment_summary': 'AI generated payment summary',
        'payment_amount': 'Payment Amount',
        'bill_reference': 'Bill Reference',
        'payment_completed': 'Payment Completed',
        'success': 'Success',
        'transactions_exported': 'Transactions exported to',
        'method': 'Method',
        'ref': 'Ref',
        'bill_no': 'Bill No',
        'date': 'Date',
        'customer': 'Customer',
        'amount': 'Amount',
        'status': 'Status',
        'close': 'Close',
        'transaction_details': 'Transaction Details',
        'please_enter_customer_name': 'Please enter customer name',
        'please_enter_phone_number': 'Please enter phone number',
        'account_already_exists': 'Account with this phone already exists',
        'saved_successfully': 'Saved successfully',
        'payment_id': 'Payment ID',
        'current_balance': 'Current Balance',
        'fully_paid': 'Fully paid',
        'paid': 'Paid',
        'ai_suggested_payment_date': 'AI suggested payment date',
        'payment_added_successfully': 'Payment added successfully',
    'bill_amount': 'Bill Amount',
    'payment_received': 'Payment received',
        'are_you_sure_to_exit': 'Are you sure you want to exit?',
        'yes': 'Yes',
        'no': 'No',
        'confirm_exit': 'Confirm Exit',

        # UI labels for update_language_ui
        'bill_details': 'Bill Details',
        'add_item': 'Add Item',
        'item': 'Item',
        'rate': 'Rate',
        'quantity': 'Quantity',
        'commission': 'Commission',
        'account_manager': 'Account Manager',
        'view_transactions': 'View Transactions',
        'remove_last_item': 'Remove Last Item',
        'new_bill': 'New Bill',
        'save_print': 'Save & Print',
        'direct_print': 'Direct Print',
        'exit_app': 'Exit App',
        'bill_preview': 'Bill Preview',
        'item_header': 'Item',
        'quantity_header': 'Qty',
        'rate_header': 'Rate',
        'comm_header': 'Comm',
        'amount_header': 'Amount',
        'total': 'Total',
        'total_commission': 'Total Commission',
        'net_total': 'Net Total',
        'ai_suggestions': 'AI Suggestions'
    },
    'hi': {
        # Fallback: reuse English strings for now; can be localized later
    }
}

# Kivy imports with animation support
try:
    from kivy.config import Config
    Config.set('graphics', 'width', '1400')
    Config.set('graphics', 'height', '900')
    Config.set('graphics', 'resizable', True)
    
    from kivy.app import App
    from kivy.lang import Builder
    from kivy.uix.screenmanager import ScreenManager, Screen, SlideTransition, FadeTransition
    from kivy.properties import StringProperty, ListProperty, NumericProperty, ObjectProperty
    from kivy.uix.boxlayout import BoxLayout
    from kivy.uix.gridlayout import GridLayout
    from kivy.uix.label import Label
    from kivy.uix.button import Button
    from kivy.uix.spinner import Spinner, SpinnerOption
    from kivy.graphics import Color, Rectangle, Line, Ellipse, RoundedRectangle, PushMatrix, PopMatrix, Rotate, Scale
    from kivy.uix.behaviors import ButtonBehavior
    from kivy.uix.popup import Popup
    from kivy.uix.scrollview import ScrollView
    from kivy.uix.textinput import TextInput
    from kivy.uix.progressbar import ProgressBar
    from kivy.core.window import Window
    from kivy.clock import Clock
    from kivy.metrics import dp
    from kivy.base import EventLoop
    from kivy.animation import Animation
    from kivy.vector import Vector
    
    # Set window properties
    Window.clearcolor = (0.95, 0.96, 0.98, 1)
    Window.minimum_width = 1200
    Window.minimum_height = 800
    
except Exception as e:
    logger.error(f"Kivy import error: {e}")
    pass

# Minimal AI assistant stub to avoid undefined symbol errors and provide
# harmless default behaviour. Replace or extend with a real implementation
# later if needed.
class AIBillingAssistant:
    def __init__(self):
        # simple in-memory history placeholder
        self.transaction_history = []

    def predict_next_item(self, customer_name, items):
        # Return an empty list (no suggestions) by default
        return []

    def detect_anomalies(self, items):
        # Return an empty list (no anomalies detected)
        return []

    def generate_payment_summary(self, customer_name, payment_amount, total_bill, total_paid):
        # Return a concise summary string
        try:
            return f"Payment recorded: Rs {float(payment_amount):.2f} for {customer_name}."
        except Exception:
            return "Payment recorded."

    def save_data(self):
        # No-op for the stub
        return

# Initialize AI Assistant (optional)
try:
    ai_assistant = AIBillingAssistant()
except Exception:
    ai_assistant = None
    logger.debug('AIBillingAssistant not available or not defined')

# Utility functions for account lookup by phone
def normalize_phone(phone):
    if not phone:
        return ''
    return ''.join(ch for ch in str(phone) if ch.isdigit())


def normalize_name(name):
    """Normalize customer names: collapse whitespace, strip, lowercase for matching."""
    if not name:
        return ''
    try:
        return ' '.join(str(name).split()).strip().lower()
    except Exception:
        return str(name).strip().lower()


class BillingScreen(Screen):
    """Main billing screen with beautiful animations and modern UI"""
    
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.items = []
        self.animation_duration = 0.3
        Clock.schedule_once(self.setup_animations, 0.1)
    
    def setup_animations(self, dt):
        """Setup initial animations and effects"""
        try:
            # Animate AI spinner
            if hasattr(self.ids, 'ai_spinner'):
                self.animate_spinner()
            
            # Setup auto-save
            Clock.schedule_interval(self.auto_update_preview, 1.0)
        except Exception as e:
            logger.error(f"Animation setup error: {e}")
    
    def animate_spinner(self):
        """Animate the AI loading spinner"""
        try:
            spinner = self.ids.ai_spinner
            if not hasattr(spinner, 'angle'):
                spinner.angle = 0
            
            def rotate_spinner(dt):
                spinner.angle = (spinner.angle + 10) % 360
                spinner.canvas.ask_update()
            
            Clock.schedule_interval(rotate_spinner, 0.05)
        except Exception:
            pass
    
    def on_customer_change(self):
        """Handle customer name changes with smooth animations"""
        try:
            customer_name = self.ids.customer_input.text.strip()
            if len(customer_name) > 2:
                # Show AI spinner with fade in
                self.show_ai_loading()
                # Schedule AI suggestions
                Clock.schedule_once(lambda dt: self.get_ai_suggestions(customer_name), 0.5)
        except Exception as e:
            logger.error(f"Customer change error: {e}")
    
    def show_ai_loading(self):
        """Show AI loading animation"""
        try:
            spinner = self.ids.ai_spinner
            anim = Animation(opacity=1, duration=0.3)
            anim.start(spinner)
        except Exception:
            pass
    
    def hide_ai_loading(self):
        """Hide AI loading animation"""
        try:
            spinner = self.ids.ai_spinner
            anim = Animation(opacity=0, duration=0.3)
            anim.start(spinner)
        except Exception:
            pass
    
    def get_ai_suggestions(self, customer_name):
        """Get AI suggestions with smooth updates"""
        try:
            if ai_assistant:
                suggestions = ai_assistant.predict_next_item(customer_name, self.items)
                self.update_ai_suggestions(suggestions)
            self.hide_ai_loading()
        except Exception as e:
            logger.error(f"AI suggestions error: {e}")
            self.hide_ai_loading()
    
    def update_ai_suggestions(self, suggestions):
        """Update AI suggestions with fade animation"""
        try:
            label = self.ids.ai_suggestions_label
            if suggestions:
                text = "\n".join([f"• {item}" for item in suggestions[:3]])
            else:
                text = "No suggestions available"
            
            # Fade out, change text, fade in
            anim_out = Animation(opacity=0, duration=0.2)
            anim_out.bind(on_complete=lambda *args: self._update_suggestion_text(label, text))
            anim_out.start(label)
        except Exception as e:
            logger.error(f"Update suggestions error: {e}")
    
    def _update_suggestion_text(self, label, text):
        """Helper to update suggestion text and fade in"""
        label.text = text
        anim_in = Animation(opacity=1, duration=0.2)
        anim_in.start(label)
    
    def add_item_row(self):
        """Add item with validation and smooth animation"""
        try:
            item_name = self.ids.item_input.text.strip()
            rate = float(self.ids.rate_input.text or 0)
            quantity = float(self.ids.quantity_input.text or 0)
            commission = float(self.ids.commission_input.text or 0)
            
            if not item_name or rate <= 0 or quantity <= 0:
                self.show_toast("Please fill all item fields correctly")
                return
            
            amount = rate * quantity
            commission_amount = amount * (commission / 100)
            net_amount = amount - commission_amount
            
            item_data = {
                'name': item_name,
                'rate': rate,
                'quantity': quantity,
                'commission': commission,
                'amount': amount,
                'net_amount': net_amount
            }
            
            self.items.append(item_data)
            self.add_item_widget(item_data)
            self.clear_item_inputs()
            self.update_totals()
            
        except ValueError:
            self.show_toast("Please enter valid numbers")
        except Exception as e:
            logger.error(f"Add item error: {e}")
            self.show_toast("Error adding item")
    
    def add_item_widget(self, item_data):
        """Add item widget with slide-in animation"""
        try:
            from kivy.factory import Factory
            
            # Create item row
            item_row = Factory.ItemRow()
            item_row.item_name = item_data['name']
            item_row.rate = item_data['rate']
            item_row.quantity = item_data['quantity']
            item_row.commission = item_data['commission']
            item_row.amount = item_data['amount']
            
            # Add with animation
            item_row.opacity = 0
            item_row.x = -item_row.width
            
            self.ids.items_grid.add_widget(item_row)
            
            # Animate in
            anim = Animation(opacity=1, x=0, duration=self.animation_duration)
            anim.start(item_row)
            
        except Exception as e:
            logger.error(f"Add item widget error: {e}")
    
    def remove_last_item(self):
        """Remove last item with slide-out animation"""
        try:
            if not self.items:
                self.show_toast("No items to remove")
                return
            
            # Remove from data
            self.items.pop()
            
            # Remove widget with animation
            grid = self.ids.items_grid
            if grid.children:
                item_widget = grid.children[0]  # Last added is first in children
                
                # Animate out
                anim = Animation(opacity=0, x=-item_widget.width, duration=self.animation_duration)
                anim.bind(on_complete=lambda *args: grid.remove_widget(item_widget))
                anim.start(item_widget)
            
            self.update_totals()
            
        except Exception as e:
            logger.error(f"Remove item error: {e}")
    
    def clear_item_inputs(self):
        """Clear item input fields"""
        try:
            self.ids.item_input.text = ''
            self.ids.rate_input.text = ''
            self.ids.quantity_input.text = ''
            self.ids.commission_input.text = ''
        except Exception:
            pass
    
    def update_totals(self):
        """Update totals with smooth number animation"""
        try:
            total = sum(item['amount'] for item in self.items)
            total_commission = sum(item['amount'] * (item['commission'] / 100) for item in self.items)
            net_total = total - total_commission
            
            # Animate number changes
            self.animate_number_change(self.ids.total_label, total, '₹')
            self.animate_number_change(self.ids.commission_label, total_commission, '₹')
            self.animate_number_change(self.ids.net_total_label, net_total, '₹')
            
            self.update_preview()
            
        except Exception as e:
            logger.error(f"Update totals error: {e}")
    
    def animate_number_change(self, label, target_value, prefix=''):
        """Animate number changes smoothly"""
        try:
            current_text = label.text.replace(prefix, '').replace(',', '')
            try:
                current_value = float(current_text)
            except:
                current_value = 0
            
            # Create animation for number counting
            def update_number(animation, widget, progression):
                value = current_value + (target_value - current_value) * progression
                widget.text = f"{prefix}{value:,.2f}"
            
            anim = Animation(duration=0.5)
            anim.bind(on_progress=update_number)
            anim.start(label)
            
        except Exception as e:
            logger.error(f"Number animation error: {e}")
    
    def auto_update_preview(self, dt):
        """Auto-update preview periodically"""
        try:
            self.update_preview()
        except Exception:
            pass
    
    def update_preview(self):
        """Update bill preview with smooth transitions"""
        try:
            preview_content = self.ids.preview_content
            preview_content.clear_widgets()
            
            if not self.items:
                label = Label(
                    text="Add items to see preview",
                    color=(0.5, 0.5, 0.5, 1),
                    size_hint_y=None,
                    height=dp(40)
                )
                preview_content.add_widget(label)
                return
            
            # Add customer info
            customer_name = self.ids.customer_input.text or "Customer"
            customer_label = Label(
                text=f"Customer: {customer_name}",
                color=(0.2, 0.2, 0.2, 1),
                size_hint_y=None,
                height=dp(30),
                font_size=dp(14),
                bold=True
            )
            preview_content.add_widget(customer_label)
            
            # Add items
            for item in self.items:
                item_text = f"{item['name']} - Qty: {item['quantity']} × ₹{item['rate']:.2f} = ₹{item['amount']:.2f}"
                item_label = Label(
                    text=item_text,
                    color=(0.3, 0.3, 0.3, 1),
                    size_hint_y=None,
                    height=dp(25),
                    font_size=dp(12),
                    text_size=(None, None)
                )
                preview_content.add_widget(item_label)
            
        except Exception as e:
            logger.error(f"Update preview error: {e}")
    
    def show_toast(self, message):
        """Show animated toast notification"""
        try:
            from kivy.factory import Factory
            
            toast = Factory.ToastNotification()
            toast.text = message
            toast.pos = (Window.width/2 - toast.width/2, Window.height - 100)
            toast.opacity = 0
            
            # Add to window
            Window.add_widget(toast)
            
            # Animate in
            anim_in = Animation(opacity=1, y=toast.y - 20, duration=0.3)
            anim_in.start(toast)
            
            # Schedule removal
            def remove_toast(dt):
                anim_out = Animation(opacity=0, y=toast.y + 50, duration=0.3)
                anim_out.bind(on_complete=lambda *args: Window.remove_widget(toast))
                anim_out.start(toast)
            
            Clock.schedule_once(remove_toast, 3.0)
            
        except Exception as e:
            logger.error(f"Toast error: {e}")
    
    def new_bill(self):
        """Create new bill with confirmation"""
        try:
            if self.items:
                # Show confirmation popup
                self.show_confirmation_popup(
                    "New Bill",
                    "Are you sure you want to create a new bill? Current items will be lost.",
                    self._confirm_new_bill
                )
            else:
                self._confirm_new_bill()
        except Exception as e:
            logger.error(f"New bill error: {e}")
    
    def _confirm_new_bill(self):
        """Confirm new bill creation"""
        try:
            self.items.clear()
            self.ids.items_grid.clear_widgets()
            self.clear_item_inputs()
            self.ids.customer_input.text = ''
            self.ids.phone_input.text = ''
            self.update_totals()
            self.show_toast("New bill created")
        except Exception as e:
            logger.error(f"Confirm new bill error: {e}")
    
    def save_and_print(self):
        """Save and print bill with progress animation"""
        try:
            if not self.items:
                self.show_toast("No items to save")
                return
            
            customer_name = self.ids.customer_input.text.strip()
            if not customer_name:
                self.show_toast("Please enter customer name")
                return
            
            # Show progress
            self.show_progress_popup("Saving and printing bill...")
            
            # Schedule save operation
            Clock.schedule_once(lambda dt: self._perform_save_and_print(customer_name), 0.1)
            
        except Exception as e:
            logger.error(f"Save and print error: {e}")
    
    def _perform_save_and_print(self, customer_name):
        """Perform actual save and print operation"""
        try:
            # Save bill logic here
            bill_data = {
                'customer': customer_name,
                'phone': self.ids.phone_input.text,
                'items': self.items,
                'total': sum(item['amount'] for item in self.items),
                'date': datetime.now().isoformat()
            }
            
            # Simulate save operation
            time.sleep(1)
            
            self.hide_progress_popup()
            self.show_toast("Bill saved and printed successfully!")
            
        except Exception as e:
            logger.error(f"Perform save error: {e}")
            self.hide_progress_popup()
            self.show_toast("Error saving bill")
    
    def direct_print(self):
        """Direct print without saving"""
        try:
            if not self.items:
                self.show_toast("No items to print")
                return
            
            self.show_toast("Printing bill...")
            # Add print logic here
            
        except Exception as e:
            logger.error(f"Direct print error: {e}")
    
    def show_confirmation_popup(self, title, message, callback):
        """Show animated confirmation popup"""
        try:
            from kivy.factory import Factory
            
            content = BoxLayout(orientation='vertical', spacing=dp(15))
            
            # Message
            msg_label = Label(
                text=message,
                color=(0.2, 0.2, 0.2, 1),
                text_size=(dp(300), None),
                halign='center'
            )
            content.add_widget(msg_label)
            
            # Buttons
            btn_layout = BoxLayout(orientation='horizontal', spacing=dp(10), size_hint_y=None, height=dp(50))
            
            cancel_btn = Button(
                text='Cancel',
                background_color=(0.9, 0.3, 0.3, 1),
                size_hint_x=0.5
            )
            
            confirm_btn = Button(
                text='Confirm',
                background_color=(0.3, 0.7, 0.4, 1),
                size_hint_x=0.5
            )
            
            btn_layout.add_widget(cancel_btn)
            btn_layout.add_widget(confirm_btn)
            content.add_widget(btn_layout)
            
            popup = Factory.AnimatedPopup(
                title=title,
                content=content,
                size_hint=(0.4, 0.3),
                auto_dismiss=False
            )
            
            cancel_btn.bind(on_release=popup.dismiss)
            confirm_btn.bind(on_release=lambda x: (callback(), popup.dismiss()))
            
            popup.open()
            
        except Exception as e:
            logger.error(f"Confirmation popup error: {e}")
    
    def show_progress_popup(self, message):
        """Show progress popup with spinner"""
        try:
            from kivy.factory import Factory
            
            content = BoxLayout(orientation='vertical', spacing=dp(20))
            
            # Progress message
            msg_label = Label(
                text=message,
                color=(0.2, 0.2, 0.2, 1),
                font_size=dp(16)
            )
            content.add_widget(msg_label)
            
            # Loading spinner
            spinner = Factory.LoadingSpinner()
            content.add_widget(spinner)
            
            self.progress_popup = Factory.AnimatedPopup(
                title='Processing',
                content=content,
                size_hint=(0.3, 0.2),
                auto_dismiss=False
            )
            
            self.progress_popup.open()
            
        except Exception as e:
            logger.error(f"Progress popup error: {e}")
    
    def hide_progress_popup(self):
        """Hide progress popup"""
        try:
            if hasattr(self, 'progress_popup'):
                self.progress_popup.dismiss()
        except Exception:
            passt('party_name','')) == name_norm and name_norm:
                        match = True
                    if match:
                        total_bill += float(t.get('net_total', t.get('total', 0) or 0) or 0)
                except Exception:
                    continue

        # Sum payments
        if os.path.exists('payments.json'):
            try:
                with open('payments.json', 'r', encoding='utf-8') as f:
                    pays = json.load(f)
            except Exception:
                pays = []
            for p in pays:
                try:
                    if phone_norm and normalize_phone(p.get('phone','')) == phone_norm:
                        total_paid += float(p.get('amount', 0) or 0)
                    elif normalize_name(p.get('customer_name','')) == name_norm and name_norm:
                        total_paid += float(p.get('amount', 0) or 0)
                except Exception:
                    continue
    except Exception:
        pass
    return total_bill, total_paid


def load_settings():
    settings_file = 'settings.json'
    default = {'auto_whatsapp': True}
    if os.path.exists(settings_file):
        try:
            with open(settings_file, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            return default
    else:
        try:
            with open(settings_file, 'w', encoding='utf-8') as f:
                json.dump(default, f, indent=2)
        except Exception:
            pass
        return default


def log_whatsapp(entry):
    """Append a log entry to whatsapp_log.json"""
    try:
        logfile = 'whatsapp_log.json'
        arr = []
        if os.path.exists(logfile):
            try:
                with open(logfile, 'r', encoding='utf-8') as f:
                    arr = json.load(f)
            except Exception:
                arr = []
        arr.append(entry)
        with open(logfile, 'w', encoding='utf-8') as f:
            json.dump(arr, f, indent=2, ensure_ascii=False)
    except Exception:
        logger.exception('Failed writing whatsapp log')


def safe_open_or_print(path, do_print=False, owner=None, retries=3, retry_delay=0.5):
    """Try to open or print a file robustly.
    - path: file path to open/print
    - do_print: if True, attempt to print; otherwise open the file
    - owner: optional object with show_error(message) to display errors to the user
    Returns True if an action was attempted, False otherwise.
    """
    try:
        # Wait for the file to appear (small retry loop) to avoid race conditions
        for attempt in range(retries):
            if os.path.exists(path):
                break
            time.sleep(retry_delay)
        if not os.path.exists(path):
            msg = f"File not found: {path}"
            logger.error(msg)
            if owner and hasattr(owner, 'show_error'):
                try:
                    owner.show_error(msg)
                except Exception:
                    pass
            return False

        if sys.platform == 'win32':
            try:
                if do_print:
                    os.startfile(path, 'print')
                else:
                    os.startfile(path)
                return True
            except Exception:
                logger.exception('Windows startfile failed')
                # fallthrough to platform-specific commands

        # macOS / Linux fallbacks
        try:
            if do_print:
                subprocess.call(['lpr', path])
            else:
                if sys.platform == 'darwin':
                    subprocess.call(['open', path])
                else:
                    subprocess.call(['xdg-open', path])
            return True
        except Exception:
            logger.exception('Fallback open/print command failed')
            if owner and hasattr(owner, 'show_error'):
                try:
                    owner.show_error(f"Failed to open/print file: {path}")
                except Exception:
                    pass
            return False
    except Exception:
        logger.exception('safe_open_or_print failed')
        return False

def get_account_by_phone(phone):
    phone_norm = normalize_phone(phone)
    accounts_file = 'accounts.json'
    if not phone_norm:
        return None
    if os.path.exists(accounts_file):
        try:
            with open(accounts_file, 'r') as f:
                accounts = json.load(f)
        except:
            accounts = []
        for acc in accounts:
            if normalize_phone(acc.get('phone', '')) == phone_norm:
                return acc
    return None

# Define the screens
class BillingScreen(Screen):
    bill_no = StringProperty('')
    items = ListProperty([])
    total = NumericProperty(0)
    total_commission = NumericProperty(0)
    net_total = NumericProperty(0)
    previous_balance = NumericProperty(0)
    current_bill_date = StringProperty('')
    selected_index = NumericProperty(-1)  # For arrow key navigation
    ai_suggestions = ListProperty([])  # AI suggestions
    current_language = StringProperty('en')  # Default language
    
    # Predefined items for selection - Updated to include specific fruits with colors
    predefined_items = [
        {"name": "Apple", "color": (0.9, 0.2, 0.2, 1)},
        {"name": "Banana", "color": (1, 1, 0.2, 1)},
        {"name": "Mango", "color": (1, 0.7, 0.2, 1)},
        {"name": "Orange", "color": (1, 0.6, 0.1, 1)},
        {"name": "Grapes", "color": (0.6, 0.2, 0.8, 1)},
        {"name": "Watermelon", "color": (0.8, 0.9, 0.6, 1)},
        {"name": "Pineapple", "color": (1, 0.9, 0.5, 1)},
        {"name": "Strawberry", "color": (0.9, 0.2, 0.4, 1)},
        {"name": "Kiwi", "color": (0.4, 0.7, 0.4, 1)},
        {"name": "Papaya", "color": (1, 0.6, 0.35, 1)},
        {"name": "Pear", "color": (0.7, 0.9, 0.6, 1)},
        {"name": "Cherry", "color": (0.85, 0.05, 0.05, 1)},
        {"name": "Blueberry", "color": (0.2, 0.35, 0.7, 1)},
        {"name": "Blackberry", "color": (0.2, 0.1, 0.3, 1)},
        {"name": "Lemon", "color": (1, 0.95, 0.2, 1)},
        {"name": "Lime", "color": (0.6, 1, 0.4, 1)}
    ]
    
    def __init__(self, **kwargs):
        super(BillingScreen, self).__init__(**kwargs)
        self._keyboard = None
        # track last suggested name to avoid repeated popups while typing
        self._last_suggested_name = None
        self.generate_bill_no()
        # Create bills directory if it doesn't exist
        try:
            os.makedirs('bills', exist_ok=True)
            logger.info("Bills directory created or already exists")
        except Exception as e:
            logger.error(f"Error creating bills directory: {e}")
        
        # Create transactions file if it doesn't exist
        if not os.path.exists('transactions.json'):
            try:
                with open('transactions.json', 'w') as f:
                    json.dump([], f)
                logger.info("Created transactions.json file")
            except Exception as e:
                logger.error(f"Error creating transactions.json: {e}")
        
        # Create accounts file if it doesn't exist
        if not os.path.exists('accounts.json'):
            try:
                with open('accounts.json', 'w') as f:
                    json.dump([], f)
                logger.info("Created accounts.json file")
            except Exception as e:
                logger.error(f"Error creating accounts.json: {e}")
        
        # Create payments file if it doesn't exist
        if not os.path.exists('payments.json'):
            try:
                with open('payments.json', 'w') as f:
                    json.dump([], f)
                logger.info("Created payments.json file")
            except Exception as e:
                logger.error(f"Error creating payments.json: {e}")
    
    def on_enter(self):
        # Bind keyboard events when the screen becomes active
        if self._keyboard:
            self._keyboard.unbind(on_key_down=self._on_key_down)
        self._keyboard = Window.request_keyboard(self._keyboard_closed, self, 'text')
        if self._keyboard:
            self._keyboard.bind(on_key_down=self._on_key_down)
        # Generate AI suggestions
        self.generate_ai_suggestions()
        # Update UI with current language
        self.update_language_ui()
        # Bind party name and phone inputs to update balance indicator live
        try:
            if hasattr(self.ids, 'party_name_input'):
                self.ids.party_name_input.bind(text=lambda inst, val: self.update_balance_indicator())
            if hasattr(self.ids, 'phone_input'):
                self.ids.phone_input.bind(text=lambda inst, val: self.update_balance_indicator())
            # Ensure balance indicator exists
            if hasattr(self.ids, 'account_balance_indicator'):
                self.update_balance_indicator()
        except Exception:
            pass
    
    def on_leave(self):
        # Unbind keyboard events when the screen is no longer active
        if self._keyboard:
            self._keyboard.unbind(on_key_down=self._on_key_down)
            self._keyboard = None
    
    def _keyboard_closed(self):
        self._keyboard = None
    
    def _on_key_down(self, keyboard, keycode, text, modifiers):
        # Handle keyboard shortcuts
        if 'ctrl' in modifiers:
            if keycode[1] == 'a':  # Ctrl+A - Add Item
                self.add_item()
                return True
            elif keycode[1] == 'n':  # Ctrl+N - New Bill
                self.new_bill()
                return True
            elif keycode[1] == 's':  # Ctrl+S - Save & Print
                self.save_and_print()
                return True
            elif keycode[1] == 'r':  # Ctrl+R - Remove Last Item
                self.remove_last_item()
                return True
            elif keycode[1] == 'm':  # Ctrl+M - Account Manager
                self.open_accounts_manager()
                return True
            elif keycode[1] == 't':  # Ctrl+T - View Transactions
                self.open_transactions_viewer()
                return True
            elif keycode[1] == 'p':  # Ctrl+P - Direct Print
                self.direct_print()
                return True
            elif keycode[1] == 'q':  # Ctrl+Q - Quit
                self.exit_app()
                return True
        elif keycode[1] == 'escape':  # Esc - Close popups
            # Try to close any open popups
            for widget in Window.children:
                if isinstance(widget, Popup):
                    widget.dismiss()
                    return True
            # If no popups, go back to billing screen if not already there
            if self.manager.current != 'billing':
                self.manager.current = 'billing'
            return True
        elif keycode[1] == 'down':  # Down arrow
            if hasattr(self, 'ids') and hasattr(self.ids, 'item_list'):
                if self.selected_index < len(self.items) - 1:
                    self.selected_index += 1
                    self.update_item_list()
                    # Scroll to the selected item
                    self.scroll_to_selected_item()
                return True
        elif keycode[1] == 'up':  # Up arrow
            if hasattr(self, 'ids') and hasattr(self.ids, 'item_list'):
                if self.selected_index > 0:
                    self.selected_index -= 1
                    self.update_item_list()
                    # Scroll to the selected item
                    self.scroll_to_selected_item()
                elif self.selected_index == 0:
                    self.selected_index = -1  # deselect
                    self.update_item_list()
                return True
        elif keycode[1] == 'delete':  # Delete key
            if self.selected_index >= 0 and self.selected_index < len(self.items):
                self.items.pop(self.selected_index)
                self.selected_index = -1  # reset selection
                self.update_item_list()
                self.update_totals()
            return True
        elif keycode[1] == 'enter':  # Enter key
            if self.selected_index >= 0 and self.selected_index < len(self.items):
                self.remove_selected_item()
            else:
                self.add_item()
            return True
        return False
    
    def scroll_to_selected_item(self):
        # Scroll to the selected item in the list
        if hasattr(self, 'ids') and hasattr(self.ids, 'item_list') and self.selected_index >= 0:
            # Calculate the position of the selected item
            item_height = 70  # Height of each item in dp
            list_height = self.ids.item_list.height
            visible_height = self.ids.item_list.parent.height
            
            # Calculate the scroll position needed to show the selected item
            scroll_position = (self.selected_index * item_height) / (list_height - visible_height)
            
            # Set the scroll position
            self.ids.item_list.parent.scroll_y = 1.0 - min(1.0, max(0.0, scroll_position))
    
    def exit_app(self):
        # Properly close the application
        App.get_running_app().stop()
    
    def generate_bill_no(self):
        # Generate a random bill number
        prefix = "BILL"
        now = datetime.now()
        date_str = now.strftime("%Y%m%d")
        random_str = ''.join(random.choices(string.digits, k=4))
        self.bill_no = f"{prefix}-{date_str}-{random_str}"
        self.current_bill_date = now.strftime('%Y-%m-%d %H:%M:%S')
        if hasattr(self, 'ids') and hasattr(self.ids, 'bill_no_input'):
            self.ids.bill_no_input.text = self.bill_no
    
    def update_item_amount(self):
        # This method is purely for future calculations, no UI updates are needed here
        pass
    
    def validate_numeric_input(self, input_text, field_name, min_value=0, max_value=None):
        """Validate numeric input and return the float value or show error"""
        try:
            value = float(input_text)
            if value < min_value:
                self.show_error(f"{field_name} must be at least {min_value}")
                return None
            if max_value is not None and value > max_value:
                self.show_error(f"{field_name} must be at most {max_value}")
                return None
            return value
        except ValueError:
            self.show_error(f"Invalid {field_name}. Please enter a valid number.")
            return None

    def open_date_picker(self):
        """Open a simple date picker popup (year/month/day spinners)."""
        try:
            # Get current date from input or default to today
            current = datetime.now()
            if hasattr(self, 'ids') and hasattr(self.ids, 'payment_date_input'):
                try:
                    txt = self.ids.payment_date_input.text
                    if txt:
                        current = datetime.strptime(txt, "%Y-%m-%d")
                except Exception:
                    current = datetime.now()

            years = [str(y) for y in range(current.year - 5, current.year + 6)]
            months = [str(m).zfill(2) for m in range(1, 13)]
            days = [str(d).zfill(2) for d in range(1, 32)]

            content = BoxLayout(orientation='vertical', spacing=dp(8), padding=dp(10))
            grid = GridLayout(cols=3, spacing=dp(6), size_hint_y=None, height=dp(120))

            year_spinner = Spinner(text=str(current.year), values=years)
            month_spinner = Spinner(text=str(current.month).zfill(2), values=months)
            day_spinner = Spinner(text=str(current.day).zfill(2), values=days)

            grid.add_widget(year_spinner)
            grid.add_widget(month_spinner)
            grid.add_widget(day_spinner)
            content.add_widget(grid)

            btns = BoxLayout(size_hint_y=None, height=dp(48), spacing=dp(8))
            ok = Button(text='OK', background_color=(0.2,0.7,0.2,1), color=(1,1,1,1))
            cancel = Button(text='Cancel', background_color=(0.7,0.2,0.2,1), color=(1,1,1,1))
            btns.add_widget(ok)
            btns.add_widget(cancel)
            content.add_widget(btns)

            popup = Popup(title='Select Date', content=content, size_hint=(None, None), size=(dp(360), dp(220)))

            def on_ok(instance):
                y = int(year_spinner.text)
                m = int(month_spinner.text)
                d = int(day_spinner.text)
                try:
                    sel = datetime(year=y, month=m, day=d)
                    if hasattr(self, 'ids') and hasattr(self.ids, 'payment_date_input'):
                        self.ids.payment_date_input.text = sel.strftime('%Y-%m-%d')
                except Exception:
                    # invalid day for month (e.g., Feb 30) — clamp to first of month
                    try:
                        sel = datetime(year=y, month=m, day=1)
                    except Exception:
                        sel = datetime.now()
                    if hasattr(self, 'ids') and hasattr(self.ids, 'payment_date_input'):
                        self.ids.payment_date_input.text = sel.strftime('%Y-%m-%d')
                popup.dismiss()

            ok.bind(on_release=on_ok)
            cancel.bind(on_release=lambda inst: popup.dismiss())
            popup.open()
        except Exception as e:
            logger.error(f"Error opening date picker: {e}")
    
    def generate_ai_suggestions(self):
        # Generate AI suggestions for the current customer
        if hasattr(self, 'ids') and hasattr(self.ids, 'party_name_input'):
            customer_name = self.ids.party_name_input.text
            if customer_name:
                # Get AI suggestions (guard if AI assistant not available)
                try:
                    if ai_assistant and hasattr(ai_assistant, 'predict_next_item'):
                        self.ai_suggestions = ai_assistant.predict_next_item(customer_name, self.items)
                    else:
                        self.ai_suggestions = []
                except Exception:
                    self.ai_suggestions = []

                # Update the UI to show suggestions
                if hasattr(self, 'ids') and hasattr(self.ids, 'ai_suggestions_label'):
                    if self.ai_suggestions:
                        try:
                            self.ids.ai_suggestions_label.text = f"AI Suggestions: {', '.join(self.ai_suggestions)}"
                        except Exception:
                            self.ids.ai_suggestions_label.text = 'AI Suggestions available'
                    else:
                        self.ids.ai_suggestions_label.text = TRANSLATIONS[self.current_language].get('no_ai_suggestions', 'No AI suggestions available')

    def on_language_change(self, text):
        """Handle language spinner selection. Map display text to language code and update UI."""
        # Map common display texts to language codes
        selected = text.strip()
        if selected in ('हिंदी', 'Hindi') or selected.lower().startswith('ह'):
            self.current_language = 'hi'
        else:
            # Default to English for any other selection
            self.current_language = 'en'

        # Update this screen's UI
        try:
            self.update_language_ui()
        except Exception:
            pass

        # Propagate language change to other screens if available
        if hasattr(self, 'manager') and self.manager:
            for screen in self.manager.screens:
                try:
                    if hasattr(screen, 'current_language'):
                        screen.current_language = self.current_language
                    if hasattr(screen, 'update_language_ui'):
                        screen.update_language_ui()
                except Exception:
                    # Don't break on propagation errors
                    continue
    
    def show_item_selection_popup(self):
        # Create a popup with a list of predefined items
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(10))
        
        # Add search box
        search_input = TextInput(
            hint_text="Search items...",
            size_hint_y=None,
            height=dp(40),
            multiline=False,
            foreground_color=(0, 0, 0, 1),  # Black text
            background_color=(1, 1, 1, 1),  # White background
        )
        content.add_widget(search_input)
        
        # Create a scrollable list of items
        scroll = ScrollView(size_hint=(1, 0.7))
        item_list = GridLayout(cols=1, size_hint_y=None, spacing=dp(5))
        item_list.bind(minimum_height=item_list.setter('height'))
        
        # Function to filter and update the item list
        def update_item_list(text=""):
            item_list.clear_widgets()
            search_text = text.lower()
            
            # Add buttons for each item with colors
            for item_data in self.predefined_items:
                if search_text in item_data["name"].lower():
                    # Highlight AI suggestions
                    is_suggested = item_data["name"] in self.ai_suggestions
                    
                    btn = Button(
                        text=item_data["name"], 
                        size_hint_y=None, 
                        height=dp(40),
                        background_color=item_data["color"],
                        background_normal='',
                        color=(0, 0, 0, 1) if sum(item_data["color"][:3]) > 1.5 else (1, 1, 1, 1)
                    )
                    
                    # Add a green border for AI suggestions (keeping this as requested)
                    if is_suggested:
                        with btn.canvas.after:
                            Color(0.2, 0.7, 0.2, 1)  # Green border
                            Line(rectangle=(btn.x, btn.y, btn.width, btn.height), width=2)
                    
                    btn.bind(on_release=partial(self.select_item, item_data["name"]))
                    item_list.add_widget(btn)
        
        # Initial update of the item list
        update_item_list()
        
        # Bind the search input to update the list
        search_input.bind(text= lambda instance, value: update_item_list(value))
        
        scroll.add_widget(item_list)
        content.add_widget(scroll)
        
        # Add a close button
        close_btn = Button(
            text="Close",
            size_hint_y=None,
            height=dp(40),
            background_color=(0.7, 0.2, 0.2, 1),
            background_normal='',
            color=(1, 1, 1, 1)  # White text
        )
        close_btn.bind(on_release=lambda instance: self.item_popup.dismiss() if getattr(self, 'item_popup', None) else None)
        content.add_widget(close_btn)

        # Compute popup size to avoid being clipped on small windows
        try:
            max_w = min(dp(420), Window.width * 0.85)
            max_h = min(dp(600), Window.height * 0.8)
        except Exception:
            max_w = dp(300)
            max_h = dp(450)

        # Create the popup
        self.item_popup = Popup(
            title="Select an Item",
            content=content,
            size_hint=(None, None),
            size=(max_w, max_h),
            auto_dismiss=True
        )

        # Focus the search input when popup opens
        try:
            def _focus_search(dt):
                try:
                    search_input.focus = True
                except Exception:
                    pass
            Clock.schedule_once(_focus_search, 0.05)
        except Exception:
            pass

        self.item_popup.open()

    def update_balance_indicator(self):
        # Show account balance next to the customer fields based on phone (preferred) or name
        if not hasattr(self, 'ids'):
            return
        phone = self.ids.phone_input.text if hasattr(self.ids, 'phone_input') else ''
        name = self.ids.party_name_input.text if hasattr(self.ids, 'party_name_input') else ''
        # Compute totals from transactions/payments to avoid stale account 'balance' values
        total_bill, total_paid = compute_account_totals(name, phone)
        # Compute remaining due as total_bill - total_paid (never negative in the UI)
        balance_due = 0.0
        advance = 0.0
        try:
            balance_due = max(0.0, float(total_bill or 0) - float(total_paid or 0))
            advance = max(0.0, float(total_paid or 0) - float(total_bill or 0))
        except Exception:
            balance_due = max(0.0, (total_bill or 0) - (total_paid or 0))
            advance = max(0.0, (total_paid or 0) - (total_bill or 0))

        # Update indicator label if present
        self.previous_balance = balance_due
        if hasattr(self.ids, 'account_balance_indicator'):
            lbl = self.ids.account_balance_indicator
            if advance > 0:
                lbl.color = (0.2, 0.7, 0.2, 1)
                lbl.text = f"Advance: ₹ {advance:.2f} (Advance)"
            elif balance_due > 0:
                lbl.color = (0.8, 0.2, 0.2, 1)
                lbl.text = f"Balance Due: ₹ {balance_due:.2f} (Due)"
            else:
                lbl.color = (0,0,0,1)
                lbl.text = "No Balance"
        # Suggest existing account if name matches an existing account (only once per distinct name to avoid spam)
        try:
            name_norm = normalize_name(name)
            if name_norm and name_norm != self._last_suggested_name:
                self.suggest_existing_account(name)
        except Exception:
            pass

    def suggest_existing_account(self, name):
        """If an existing account matches the given name (normalized), ask the user whether to use it.
        This is a lightweight, non-blocking prompt that fills phone and updates indicators if the user accepts.
        """
        try:
            if not name or not hasattr(self, 'ids'):
                return
            name_norm = normalize_name(name)
            if not name_norm:
                return
            accounts_file = 'accounts.json'
            if not os.path.exists(accounts_file):
                return
            with open(accounts_file, 'r', encoding='utf-8') as f:
                accounts = json.load(f)
            match = None
            for acc in accounts:
                try:
                    if normalize_name(acc.get('name','')) == name_norm:
                        match = acc
                        break
                except Exception:
                    continue
            if not match:
                return

            # Avoid repeating the same suggestion
            self._last_suggested_name = name_norm

            # Only suggest if phone field is empty or differs from stored phone
            try:
                current_phone = (self.ids.phone_input.text or '').strip()
            except Exception:
                current_phone = ''
            stored_phone = match.get('phone','') or ''
            if current_phone and normalize_phone(current_phone) == normalize_phone(stored_phone):
                # nothing to do
                return

            # Build popup asking whether to use existing account
            content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(10))
            content.add_widget(Label(text=f"An account named '{match.get('name','')}' already exists. Use this account?", halign='center'))
            btns = BoxLayout(size_hint_y=None, height=dp(44), spacing=dp(8))
            yes = Button(text='Yes', background_color=(0.2,0.7,0.2,1), color=(1,1,1,1))
            no = Button(text='No', background_color=(0.7,0.2,0.2,1), color=(1,1,1,1))
            btns.add_widget(yes)
            btns.add_widget(no)
            content.add_widget(btns)
            popup = Popup(title='Use existing account?', content=content, size_hint=(None,None), size=(dp(420), dp(160)))

            def on_yes(instance):
                try:
                    # fill phone and update indicators
                    try:
                        self.ids.phone_input.text = match.get('phone','')
                    except Exception:
                        pass
                    # Refresh balance indicator
                    try:
                        self.update_balance_indicator()
                    except Exception:
                        pass
                finally:
                    popup.dismiss()

            def on_no(instance):
                popup.dismiss()

            yes.bind(on_release=on_yes)
            no.bind(on_release=on_no)
            popup.open()
        except Exception:
            # Don't let suggestion failures interrupt the user
            try:
                self._last_suggested_name = normalize_name(name)
            except Exception:
                pass
    
    def select_item(self, item_text, *args):
        # If item requires weight/quantity (e.g., bananas), prompt for weight before selecting
        weight_items = {'Banana', 'Mango', 'Watermelon', 'Pineapple', 'Papaya'}

        # Suppress automatic suggestion popups while we're programmatically setting the item
        try:
            self._suppress_suggestions = True
            Clock.schedule_once(lambda dt: setattr(self, '_suppress_suggestions', False), 0.12)
        except Exception:
            pass

        def _set_item(qty=None):
            if hasattr(self, 'ids') and hasattr(self.ids, 'item_input'):
                self.ids.item_input.text = item_text
            if qty is not None and hasattr(self, 'ids') and hasattr(self.ids, 'qty_input'):
                try:
                    self.ids.qty_input.text = str(float(qty))
                except Exception:
                    self.ids.qty_input.text = str(qty)
            # Dismiss the item selection popup slightly after setting fields to avoid
            # race conditions with the weight popup and focus issues on some platforms.
            try:
                def _delayed_close(dt):
                    try:
                        if getattr(self, 'item_popup', None):
                            self.item_popup.dismiss()
                    except Exception:
                        pass
                    try:
                        # Return focus to the item input so user can continue quickly
                        if hasattr(self, 'ids') and hasattr(self.ids, 'item_input'):
                            self.ids.item_input.focus = True
                    except Exception:
                        pass
                Clock.schedule_once(_delayed_close, 0.05)
            except Exception:
                pass

        if item_text in weight_items:
            # Ask for weight/quantity
            content = BoxLayout(orientation='vertical', spacing=dp(8), padding=dp(10))
            content.add_widget(Label(text=f"Enter weight/quantity for {item_text}", halign='center'))
            weight_input = TextInput(multiline=False, input_filter='float', hint_text='e.g. 1.25 (kg)')
            content.add_widget(weight_input)
            btns = BoxLayout(size_hint_y=None, height=dp(44), spacing=dp(8))
            ok = Button(text='OK', background_color=(0.2,0.7,0.2,1), color=(1,1,1,1))
            cancel = Button(text='Cancel', background_color=(0.7,0.2,0.2,1), color=(1,1,1,1))
            btns.add_widget(ok)
            btns.add_widget(cancel)
            content.add_widget(btns)

            weight_popup = Popup(title='Quantity / Weight', content=content, size_hint=(None,None), size=(dp(300), dp(200)))

            def do_ok(instance):
                val = weight_input.text.strip()
                if not val:
                    # default to 1
                    val = '1'
                _set_item(qty=val)
                weight_popup.dismiss()

            def do_cancel(instance):
                weight_popup.dismiss()

            ok.bind(on_release=do_ok)
            cancel.bind(on_release=do_cancel)
            weight_popup.open()
        else:
            _set_item()

    def on_item_input_text(self, text):
        """Show a compact suggestions popup as the user types."""
        try:
            # If suggestions are temporarily suppressed (we're programmatically setting fields), do nothing
            if getattr(self, '_suppress_suggestions', False):
                return
            # Find matching predefined items by prefix
            q = (text or '').strip()
            if not q:
                try:
                    self._dismiss_suggestions()
                except Exception:
                    pass
                return

            qlow = q.lower()
            matches = [itm['name'] for itm in self.predefined_items if itm['name'].lower().startswith(qlow)]
            if matches:
                self._show_suggestions_popup(matches)
            else:
                self._dismiss_suggestions()
        except Exception:
            logger.exception('on_item_input_text failed')

    def _show_suggestions_popup(self, matches):
        try:
            # Reuse an existing popup if present
            if hasattr(self, '_suggestions_popup') and self._suggestions_popup:
                try:
                    self._suggestions_popup.content.clear_widgets()
                except Exception:
                    pass
            else:
                content = BoxLayout(orientation='vertical', spacing=dp(4), padding=dp(6))
                popup = Popup(title='Suggestions', content=content, size_hint=(None, None), size=(dp(240), dp(180)))
                self._suggestions_popup = popup
            content = BoxLayout(orientation='vertical', spacing=dp(4), padding=dp(6))
            # Add a button for each match
            for name in matches[:10]:
                btn = Button(text=name, size_hint_y=None, height=dp(36), background_color=(1,1,1,1), color=(0,0,0,1))
                # Dismiss suggestions first, then perform selection to avoid overlapping popups / focus glitches
                btn.bind(on_release=lambda inst, nm=name: (self._dismiss_suggestions(), self.select_item(nm)))
                content.add_widget(btn)

            # A small dismiss row
            close = Button(text='Close', size_hint_y=None, height=dp(30), background_color=(0.7,0.2,0.2,1), color=(1,1,1,1))
            close.bind(on_release=lambda inst: self._dismiss_suggestions())
            content.add_widget(close)

            # Replace popup content and open
            try:
                self._suggestions_popup.content = content
            except Exception:
                pass
            # Open if not open
            try:
                if not getattr(self._suggestions_popup, '_window', None):
                    self._suggestions_popup.open()
            except Exception:
                try:
                    self._suggestions_popup.open()
                except Exception:
                    pass
        except Exception:
            logger.exception('_show_suggestions_popup failed')

    def _dismiss_suggestions(self):
        try:
            if hasattr(self, '_suggestions_popup') and self._suggestions_popup:
                try:
                    self._suggestions_popup.dismiss()
                except Exception:
                    pass
                self._suggestions_popup = None
        except Exception:
            pass

    def on_item_input_enter(self):
        """When user presses Enter in the item input: choose first suggestion or add the item."""
        try:
            text = self.ids.item_input.text.strip() if hasattr(self, 'ids') and hasattr(self.ids, 'item_input') else ''
            if not text:
                return
            # If suggestions visible, pick first
            qlow = text.lower()
            matches = [itm['name'] for itm in self.predefined_items if itm['name'].lower().startswith(qlow)]
            if matches:
                # select the first match
                self.select_item(matches[0])
                self._dismiss_suggestions()
                return

            # Otherwise act as pressing Add Item (OK)
            try:
                self.add_item()
            except Exception:
                logger.exception('Failed to add item on Enter')
        except Exception:
            logger.exception('on_item_input_enter failed')
    
    def add_item(self):
        # Get item details from form
        if not hasattr(self, 'ids'):
            return
            
        item_name = self.ids.item_input.text
        rate_text = self.ids.rate_input.text
        quantity_text = self.ids.qty_input.text
        commission_text = self.ids.comm_input.text
        
        # Validate inputs
        if not all([item_name, rate_text, quantity_text, commission_text]):
            self.show_error(TRANSLATIONS[self.current_language]['please_fill_all_item_fields'])
            return
        
        # Validate numeric inputs
        rate = self.validate_numeric_input(rate_text, "rate", min_value=0.01)
        if rate is None:
            return
            
        quantity = self.validate_numeric_input(quantity_text, "quantity", min_value=0.01)
        if quantity is None:
            return
        # Validate commission input and convert to float
        commission = self.validate_numeric_input(commission_text, "commission", min_value=0)
        if commission is None:
            return
        
        # Find the color for this item
        item_color = (0.9, 0.9, 0.9, 1)  # Default light gray
        for item_data in self.predefined_items:
            if item_data["name"] == item_name:
                item_color = item_data["color"]
                break
        
        # Calculate amount and commission amount
        amount = rate * quantity
        commission_amount = amount * (commission / 100.0)
        
        # Add item to list
        item = {
            'name': item_name,
            'rate': rate,
            'quantity': quantity,
            'commission': commission,
            'amount': amount,
            'commission_amount': commission_amount,
            'color': item_color
        }
        self.items.append(item)
        
        # Update the UI
        self.update_item_list()
        self.update_totals()
        
        # Clear the form
        self.clear_item_form()
        
        # Check for anomalies using AI (guarded)
        try:
            if ai_assistant and hasattr(ai_assistant, 'detect_anomalies'):
                anomalies = ai_assistant.detect_anomalies(self.items)
            else:
                anomalies = []
        except Exception:
            anomalies = []

        if anomalies:
            try:
                self.show_anomaly_warning(anomalies)
            except Exception:
                pass
    
    def show_anomaly_warning(self, anomalies):
        # Show anomaly warning popup
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(10))
        
        content.add_widget(Label(text=TRANSLATIONS[self.current_language]['ai_detected_anomalies'], bold=True, color=(0, 0, 0, 1)))
        
        for anomaly in anomalies:
            content.add_widget(Label(text=f"• {anomaly}", halign='left', color=(0, 0, 0, 1)))
        
        close_btn = Button(text='OK', size_hint_y=None, height=dp(40), 
                          background_color=(0.2, 0.6, 0.9, 1),  # Blue background
                          color=(1, 1, 1, 1))  # White text
        # (no-op here)
        content.add_widget(close_btn)
        
        popup = Popup(
            title=TRANSLATIONS[self.current_language]['anomaly_detection'],
            content=content,
            size_hint=(None, None),
            size=(dp(400), dp(200))
        )
        
        close_btn.bind(on_press=popup.dismiss)
        popup.open()
    
    def update_item_list(self):
        # Clear the current item list
        if not hasattr(self, 'ids') or not hasattr(self.ids, 'item_list'):
            return
        self.ids.item_list.clear_widgets()

        # Add each item to the list
        for i, item in enumerate(self.items):
            item_layout = BoxLayout(
                size_hint_y=None,
                height=dp(60),
                spacing=dp(6),
                padding=dp(6)
            )

            bg_color = item.get('color', (0.9, 0.9, 0.9, 1))
            if sum(bg_color[:3]) < 1.5:
                bg_color = tuple(min(1.0, c + 0.4) for c in bg_color[:3]) + (1,)

            if i == self.selected_index:
                highlight_color = tuple(min(1.0, c + 0.25) for c in bg_color[:3]) + (1,)
                with item_layout.canvas.before:
                    Color(*highlight_color)
                    self.rect = Rectangle(pos=item_layout.pos, size=item_layout.size)
                item_layout.bind(pos=self.update_rect, size=self.update_rect)
            else:
                with item_layout.canvas.before:
                    Color(*bg_color)
                    self.rect = Rectangle(pos=item_layout.pos, size=item_layout.size)
                item_layout.bind(pos=self.update_rect, size=self.update_rect)

            item_name_label = Label(
                text=f"[b]{item['name']}[/b]",
                size_hint_x=0.35,
                halign='left',
                valign='middle',
                color=(0, 0, 0, 1),
                font_size='18sp',
                markup=True
            )
            item_name_label.text_size = (item_name_label.width - dp(10), None)
            item_name_label.bind(texture_size=lambda instance, value: setattr(instance, 'height', value[1]))
            item_layout.add_widget(item_name_label)

            qty_label = Label(
                text=f"{item['quantity']:.2f}",
                size_hint_x=0.1,
                halign='center',
                valign='middle',
                color=(0, 0, 0, 1),
                font_size='16sp'
            )
            qty_label.text_size = (qty_label.width, None)
            item_layout.add_widget(qty_label)

            rate_label = Label(
                text=f"Rs. {item['rate']:.2f}",
                size_hint_x=0.13,
                halign='center',
                valign='middle',
                color=(0, 0, 0, 1),
                font_size='16sp'
            )
            rate_label.text_size = (rate_label.width, None)
            item_layout.add_widget(rate_label)

            comm_label = Label(
                text=f"{item['commission']:.2f}%",
                size_hint_x=0.12,
                halign='center',
                valign='middle',
                color=(0, 0, 0, 1),
                font_size='16sp'
            )
            comm_label.text_size = (comm_label.width, None)
            item_layout.add_widget(comm_label)

            comm_amount_label = Label(
                text=f"{item.get('commission_amount', 0):.2f}",
                size_hint_x=0.13,
                halign='center',
                valign='middle',
                color=(0, 0, 0, 1),
                font_size='16sp'
            )
            comm_amount_label.text_size = (comm_amount_label.width, None)
            item_layout.add_widget(comm_amount_label)

            amount_label = Label(
                text=f"Rs. {item['amount']:.2f}",
                size_hint_x=0.17,
                halign='center',
                valign='middle',
                bold=True,
                color=(0, 0, 0, 1),
                font_size='16sp'
            )
            amount_label.text_size = (amount_label.width, None)
            item_layout.add_widget(amount_label)

            self.ids.item_list.add_widget(item_layout)
    
    def update_rect(self, instance, value):
        if hasattr(self, 'rect'):
            self.rect.pos = instance.pos
            self.rect.size = instance.size
    
    def update_totals(self):
        # Calculate totals
        self.total = sum(item['amount'] for item in self.items)
        self.total_commission = sum(item['commission_amount'] for item in self.items)
        # Net total reflects the payable amount (commission is recorded separately)
        self.net_total = self.total + self.total_commission
    
    def clear_item_form(self):
        # Clear the item form fields
        if hasattr(self, 'ids'):
            self.ids.item_input.text = ''
            self.ids.rate_input.text = ''
            self.ids.qty_input.text = ''
            self.ids.comm_input.text = '0.00'
            # Set focus to the first input field
            self.ids.item_input.focus = True
    
    def remove_last_item(self):
        if not self.items:
            self.show_error(TRANSLATIONS[self.current_language]['no_items_to_remove'])
            return
        
        # Remove the last item
        self.items.pop()
        
        # Update the UI
        self.update_item_list()
        self.update_totals()
    
    def remove_selected_item(self):
        if self.selected_index >= 0 and self.selected_index < len(self.items):
            self.items.pop(self.selected_index)
            self.selected_index = -1
            self.update_item_list()
            self.update_totals()

    def new_bill(self):
        # Generate a new bill number
        self.generate_bill_no()

        # Clear items
        self.items = []
        self.selected_index = -1  # Reset selection

        # Clear form fields
        if hasattr(self, 'ids'):
            self.ids.bill_type_spinner.text = TRANSLATIONS[self.current_language]['customer']
            self.ids.category_spinner.text = TRANSLATIONS[self.current_language]['white_bill']
            self.ids.party_name_input.text = ''
            self.ids.phone_input.text = ''
            self.clear_item_form()

        # Update UI
        self.update_item_list()
        self.update_totals()

        # Clear AI suggestions
        self.ai_suggestions = []
        if hasattr(self, 'ids') and hasattr(self.ids, 'ai_suggestions_label'):
            self.ids.ai_suggestions_label.text = TRANSLATIONS[self.current_language]['no_ai_suggestions']

    def generate_pdf_content(self, pdf, bill_data):
        # Reusable method for generating a styled bill PDF similar to the sample
        try:
            pdf.set_auto_page_break(auto=True, margin=15)
            pdf.set_font("Arial", size=12)
            page_width = pdf.w - 2 * pdf.l_margin

            # Header block similar to the requested UI
            pdf.set_fill_color(57, 102, 171)
            pdf.set_text_color(255, 255, 255)
            pdf.set_font('Arial', 'B', 22)
            pdf.cell(page_width, 26, 'IDDIQUE FRUITS COMPANY', border=0, ln=1, align='C', fill=True)
            pdf.ln(1)
            pdf.set_font('Arial', 'B', 12)
            pdf.cell(page_width * 0.6, 8, 'Business Name: Siddique Fruits Company', border=0)
            pdf.cell(page_width * 0.4, 8, 'GSTIN: 27AAACB1234A1Z5', border=0, align='R')
            pdf.ln(6)
            pdf.set_font('Arial', '', 10)
            pdf.cell(page_width * 0.6, 6, 'Address: 123 Main Rd, City', border=0)
            pdf.cell(page_width * 0.4, 6, f"Invoice No: {bill_data.get('bill_no','')}", border=0, align='R')
            pdf.ln(8)

            pdf.set_text_color(0, 0, 0)
            pdf.cell(page_width * 0.5, 6, f"Bill To: {bill_data.get('party_name','')}", ln=0)
            pdf.cell(page_width * 0.5, 6, f"Phone: {bill_data.get('phone', '')}", ln=1, align='R')
            pdf.cell(page_width * 0.5, 6, f"Date: {bill_data.get('current_bill_date', bill_data.get('date',''))}", ln=0)
            pdf.cell(page_width * 0.5, 6, f"Previous Balance: Rs. {bill_data.get('previous_balance', 0):.2f}", ln=1, align='R')
            pdf.ln(4)

            pdf.set_font('Arial', 'B', 11)
            pdf.set_fill_color(211, 227, 252)   
            col_widths = [16, 85, 23, 20, 25, 32, 26]
            headers = ['S.No', 'Goods Description', 'HSN', 'QTY', 'MRP', 'Commission', 'Amount']
            for w, h in zip(col_widths, headers):
                pdf.cell(w, 10, txt=h, border=1, align='C', fill=True)
            pdf.ln()

            pdf.set_font('Arial', '', 10)
            for idx, item in enumerate(bill_data.get('items', []), start=1):
                qty = float(item.get('quantity', 0) or 0)
                rate = float(item.get('rate', 0) or 0)
                comm_pct = float(item.get('commission', 0) or 0)
                amount = float(item.get('amount', 0) or 0)
                comm_amt = float(item.get('commission_amount', 0) or 0)

                pdf.cell(col_widths[0], 8, str(idx), border=1, align='C')
                pdf.cell(col_widths[1], 8, item.get('name', ''), border=1)
                pdf.cell(col_widths[2], 8, item.get('hsn', ''), border=1)
                pdf.cell(col_widths[3], 8, str(int(qty)) if qty.is_integer() else f"{qty:.2f}", border=1, align='C')
                pdf.cell(col_widths[4], 8, f"{rate:.2f}", border=1, align='R')
                pdf.cell(col_widths[5], 8, f"{comm_pct:.2f}% / Rs {comm_amt:.2f}", border=1, align='C')
                pdf.cell(col_widths[6], 8, f"{amount:.2f}", border=1, align='R')
                pdf.ln()

            pdf.ln(8)

            pdf.set_font('Arial', 'B', 12)
            pdf.set_fill_color(240, 240, 240)
            pdf.cell(page_width * 0.65, 8, 'Total', border=1, fill=True)
            pdf.cell(page_width * 0.35, 8, f"Rs. {bill_data.get('total',0):.2f}", border=1, align='R', fill=True)
            pdf.ln()
            pdf.set_font('Arial', '', 12)
            pdf.cell(page_width * 0.65, 8, 'Total Commission', border=1)
            pdf.cell(page_width * 0.35, 8, f"Rs. {bill_data.get('total_commission',0):.2f}", border=1, align='R')
            pdf.ln()
            pdf.set_font('Arial', 'B', 13)
            pdf.cell(page_width * 0.65, 9, 'Net Total', border=1, fill=True)
            pdf.cell(page_width * 0.35, 9, f"Rs. {bill_data.get('net_total',0):.2f}", border=1, align='R', fill=True)
            pdf.ln(12)

            pdf.set_font('Arial', '', 11)
            pdf.cell(page_width / 3, 7, f"Previous Balance: Rs. {bill_data.get('previous_balance', 0):.2f}", border=1)
            pdf.cell(page_width / 3, 7, f"Current Bill: Rs. {bill_data.get('total',0):.2f}", border=1)
            pdf.cell(page_width / 3, 7, f"Total Balance: Rs. {bill_data.get('account_balance', bill_data.get('net_total',0)):.2f}", border=1)
            pdf.ln(12)

            pdf.set_font('Arial', 'B', 12)
            pdf.cell(page_width, 6, 'For Siddique Fruits Company', ln=1, align='R')
            pdf.cell(page_width, 6, 'Authorised Signatory', ln=1, align='R')
            pdf.ln(6)
            pdf.set_font('Arial', 'I', 9)
            pdf.cell(0, 5, 'Thank you for your business. Please keep this bill for your records.', ln=1, align='C')
        except Exception:
            # If PDF generation fails, at least insert a minimal block so the caller can proceed
            try:
                pdf.set_font('Arial', '', 12)
                pdf.cell(0, 10, txt=f"Bill No: {bill_data.get('bill_no','')}", ln=True)
                pdf.cell(0, 10, txt=f"Net Total: Rs. {bill_data.get('net_total',0):.2f}", ln=True)
            except Exception:
                pass
    
    def record_transaction(self, bill_data, status="Pending"):
    # Record the transaction in the transactions file
        transactions_file = 'transactions.json'
        transactions = []
        
        # Load existing transactions if file exists
        if os.path.exists(transactions_file):
            try:
                with open(transactions_file, 'r') as f:
                    transactions = json.load(f)
            except:
                transactions = []
        
        # Add status to bill_data
        bill_data['status'] = status
        
        # Append the new transaction
        transactions.append(bill_data)
        
        # Save back to file
        try:
            with open(transactions_file, 'w') as f:
                json.dump(transactions, f, indent=4)
            logger.info("Transaction recorded successfully")
        except Exception as e:
            logger.error(f"Error recording transaction: {e}")
            self.show_error(f"Error recording transaction: {e}")
            return
        
        # Update AI data (guarded)
        try:
            if ai_assistant:
                try:
                    ai_assistant.transaction_history = transactions
                    if hasattr(ai_assistant, 'save_data'):
                        ai_assistant.save_data()
                except Exception:
                    logger.exception('Failed updating AI transaction history')
        except Exception:
            pass
        
        # Update customer's total bill amount (prefer phone match when available)
        try:
            # Do NOT auto-create accounts during transaction recording. Creation must be explicit via user prompt.
            self.update_customer_bill_amount(bill_data['party_name'], bill_data['net_total'], bill_data.get('phone',''), create_if_missing=False)
        except Exception:
            logger.exception('Failed updating customer bill amount')

        # Update account balance based on transaction type
        try:
            self.update_account_balance(bill_data['party_name'], bill_data['net_total'], bill_data['bill_type'])
        except Exception:
            logger.exception('Failed updating account balance')

        # Schedule sending bill SMS to customer phone (best-effort)
        try:
            phone = bill_data.get('phone') or ''
            if phone and normalize_phone(phone):
                # Schedule a send within ~2 seconds (non-blocking)
                self.schedule_send_sms(phone, bill_data, delay=2)
        except Exception:
            # Don't let SMS failures affect transaction
            logger.exception("Failed to schedule SMS send")

    def build_bill_sms_text(self, bill_data, max_len=480):
        """Create a concise bill summary suitable for SMS (fits within long SMS length).
        Returns a plain-text string.
        """
        try:
            parts = []
            parts.append(f"Bill:{bill_data.get('bill_no','')}")
            parts.append(f"Name:{bill_data.get('party_name','')}")
            parts.append(f"Total:Rs {bill_data.get('net_total',0):.2f}")
            # include up to 4 items
            items = bill_data.get('items', [])[:4]
            if items:
                item_parts = []
                for it in items:
                    item_parts.append(f"{it.get('name','')}-{int(it.get('quantity',0))}x")
                parts.append('Items:'+','.join(item_parts))
            remaining_balance = bill_data.get('remaining_balance')
            if remaining_balance is None:
                payment_details = bill_data.get('payment_details') or {}
                remaining_balance = payment_details.get('remaining_balance')
            if remaining_balance is not None:
                try:
                    remaining_balance = float(remaining_balance or 0)
                    parts.append(f"Remaining:Rs {remaining_balance:.2f}")
                except Exception:
                    pass
            parts.append(f"Date:{bill_data.get('date','')}")
            msg = ' | '.join(parts)
            if len(msg) > max_len:
                msg = msg[:max_len-3] + '...'
            return msg
        except Exception:
            return f"Bill:{bill_data.get('bill_no','')} Total:Rs {bill_data.get('net_total',0):.2f}"

    def schedule_send_sms(self, phone, bill_data, delay=2):
        """Schedule sending SMS after `delay` seconds using a background thread."""
        try:
            settings = load_settings()
            # Only schedule if auto_whatsapp enabled (admin setting)
            if not settings.get('auto_whatsapp', True):
                logger.info('Auto WhatsApp disabled in settings; not scheduling message')
                return
            Clock.schedule_once(lambda dt: threading.Thread(target=self._send_bill_sms, args=(phone, bill_data)).start(), delay)
        except Exception:
            logger.exception("schedule_send_sms failed")

    def _send_bill_sms(self, phone, bill_data):
        """Send messages via Twilio (WhatsApp + SMS) if configured, otherwise write to local outbox as fallback.
        The function will attempt WhatsApp (if TWILIO_WHATSAPP_FROM is set) and SMS. If a public BILL_BASE_URL
        is provided and the PDF exists at bills/{bill_no}.pdf it will include a MediaUrl for richer messages.
        """
        try:
            phone_norm = normalize_phone(phone)
            if not phone_norm:
                logger.info("No valid phone to send message")
                return

            # Ensure phone with + prefix for Twilio
            to_number = phone_norm if phone_norm.startswith('+') else f"+{phone_norm}"

            # Build message bodies
            sms_body = self.build_bill_sms_text(bill_data)
            wa_body = self.build_bill_whatsapp_text(bill_data)

            tw_sid = os.environ.get('TWILIO_ACCOUNT_SID')
            tw_token = os.environ.get('TWILIO_AUTH_TOKEN')
            tw_from_sms = os.environ.get('TWILIO_FROM')
            tw_from_wa = os.environ.get('TWILIO_WHATSAPP_FROM')
            bill_base = os.environ.get('BILL_BASE_URL')  # e.g. https://cdn.example.com/bills

            media_url = None
            try:
                if bill_base:
                    # assume PDF saved to bills/{bill_no}.pdf
                    candidate = os.path.join('bills', f"{bill_data.get('bill_no')}.pdf")
                    if os.path.exists(candidate):
                        media_url = bill_base.rstrip('/') + f"/bills/{bill_data.get('bill_no')}.pdf"
            except Exception:
                media_url = None

            # If Twilio is configured and requests is available, attempt WhatsApp then SMS
            if tw_sid and tw_token and requests:
                url = f"https://api.twilio.com/2010-04-01/Accounts/{tw_sid}/Messages.json"
                # 1) Send WhatsApp if configured
                if tw_from_wa:
                    try:
                        wa_to = f"whatsapp:{to_number}"
                        wa_from = tw_from_wa if tw_from_wa.startswith('whatsapp:') else f"whatsapp:{tw_from_wa}"
                        data = {
                            'To': wa_to,
                            'From': wa_from,
                            'Body': wa_body
                        }
                        if media_url:
                            data['MediaUrl'] = media_url
                        resp = requests.post(url, data=data, auth=(tw_sid, tw_token), timeout=10)
                        if resp.status_code in (200,201):
                            logger.info(f"WhatsApp sent via Twilio to {to_number}")
                        else:
                            logger.warning(f"Twilio WhatsApp failed: {resp.status_code} {resp.text}")
                    except Exception:
                        logger.exception("Exception while sending WhatsApp via Twilio")

                # 2) Send SMS/MMS if FROM configured
                if tw_from_sms:
                    try:
                        sms_to = to_number
                        data = {
                            'To': sms_to,
                            'From': tw_from_sms,
                            'Body': sms_body
                        }
                        if media_url:
                            data['MediaUrl'] = media_url
                        resp = requests.post(url, data=data, auth=(tw_sid, tw_token), timeout=10)
                        if resp.status_code in (200,201):
                            logger.info(f"SMS/MMS sent via Twilio to {sms_to}")
                            return
                        else:
                            logger.warning(f"Twilio SMS/MMS failed: {resp.status_code} {resp.text}")
                    except Exception:
                        logger.exception("Exception while sending SMS/MMS via Twilio")

            # Fallback: append message(s) to local outbox file for manual send or review
            outbox = 'sms_outbox.json'
            entry = {
                'to': phone_norm,
                'sms_body': sms_body,
                'whatsapp_body': wa_body,
                'media_url': media_url,
                'bill_no': bill_data.get('bill_no'),
                'timestamp': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
            }
            try:
                if os.path.exists(outbox):
                    with open(outbox, 'r', encoding='utf-8') as f:
                        arr = json.load(f)
                else:
                    arr = []
                arr.append(entry)
                with open(outbox, 'w', encoding='utf-8') as f:
                    json.dump(arr, f, ensure_ascii=False, indent=2)
                logger.info(f"Appended message to outbox for {phone_norm}")
                # If Twilio not configured, open WhatsApp Web as a fallback so user can send the message manually
                try:
                    if not (tw_sid and tw_token and requests):
                        import webbrowser
                        from urllib.parse import quote_plus
                        wa_text = quote_plus(wa_body)
                        wa_url = f"https://api.whatsapp.com/send?phone={to_number}&text={wa_text}"
                        webbrowser.open(wa_url)
                        logger.info(f"Opened WhatsApp Web for {to_number} as fallback")
                except Exception:
                    logger.exception('WhatsApp Web fallback failed')
            except Exception:
                logger.exception("Failed to write SMS outbox")
            # Try WhatsApp Cloud API (Meta) if configured and requests is available
            try:
                wa_token = os.environ.get('WA_CLOUD_TOKEN') or os.environ.get('WHATSAPP_CLOUD_TOKEN')
                wa_phone_id = os.environ.get('WA_PHONE_NUMBER_ID') or os.environ.get('WHATSAPP_PHONE_NUMBER_ID')
                if wa_token and wa_phone_id and requests:
                    # to_number must be in international format without '+' per Meta API
                    wa_to = to_number.lstrip('+')
                    headers = {'Authorization': f'Bearer {wa_token}', 'Content-Type': 'application/json'}
                    # Prefer sending media if available
                    if media_url:
                        payload = {
                            'messaging_product': 'whatsapp',
                            'to': wa_to,
                            'type': 'image',
                            'image': {'link': media_url, 'caption': wa_body}
                        }
                    else:
                        payload = {
                            'messaging_product': 'whatsapp',
                            'to': wa_to,
                            'type': 'text',
                            'text': {'body': wa_body}
                        }
                    wa_url = f'https://graph.facebook.com/v15.0/{wa_phone_id}/messages'
                    try:
                        resp = requests.post(wa_url, headers=headers, json=payload, timeout=10)
                        if resp.status_code in (200, 201):
                            logger.info(f"WhatsApp Cloud message sent to {wa_to}")
                            return
                        else:
                            logger.warning(f"WhatsApp Cloud API failed: {resp.status_code} {resp.text}")
                    except Exception:
                        logger.exception('Exception while sending via WhatsApp Cloud API')
            except Exception:
                logger.exception('WhatsApp Cloud send fallback failed')
        except Exception:
            logger.exception("_send_bill_sms failed")

    def build_bill_whatsapp_text(self, bill_data, max_items=8):
        """Build a more detailed, nicely formatted message for WhatsApp (supports line breaks)."""
        try:
            lines = []
            lines.append(f"*Bill*: {bill_data.get('bill_no','')}")
            lines.append(f"*Customer*: {bill_data.get('party_name','')}")
            lines.append(f"*Total*: Rs {bill_data.get('net_total',0):.2f}")
            remaining_balance = bill_data.get('remaining_balance')
            if remaining_balance is None:
                payment_details = bill_data.get('payment_details') or {}
                remaining_balance = payment_details.get('remaining_balance')
            if remaining_balance is not None:
                try:
                    remaining_balance = float(remaining_balance or 0)
                    lines.append(f"*Remaining*: Rs {remaining_balance:.2f}")
                except Exception:
                    pass
            lines.append("")
            items = bill_data.get('items', [])[:max_items]
            if items:
                lines.append("*Items*:")
                for it in items:
                    lines.append(f"- {it.get('name','')} x{int(it.get('quantity',0))} @ Rs {it.get('rate',0):.2f}")
            lines.append("")
            if bill_data.get('date'):
                lines.append(f"*Date*: {bill_data.get('date')}")
            lines.append("\nThank you for your purchase! For queries reply to this message.")
            msg = "\n".join(lines)
            return msg
        except Exception:
            return self.build_bill_sms_text(bill_data)
    
    def update_customer_bill_amount(self, customer_name, bill_amount, phone='', create_if_missing=False):
        # Update the customer's total bill amount in the accounts file
        accounts_file = 'accounts.json'
        accounts = []

        # Load existing accounts if file exists
        if os.path.exists(accounts_file):
            try:
                with open(accounts_file, 'r', encoding='utf-8') as f:
                    accounts = json.load(f)
            except Exception:
                accounts = []

        # Normalize provided phone once
        provided_phone_norm = normalize_phone(phone) if phone else ''

        # Find and update the customer's account (prefer phone match, then name)
        found = False
        for account in accounts:
            try:
                acc_phone_norm = normalize_phone(account.get('phone','')) if account.get('phone') else ''
                name_match = normalize_name(account.get('name','')) == normalize_name(customer_name)
                phone_match = provided_phone_norm and acc_phone_norm == provided_phone_norm
                if phone_match or name_match:
                    # Delegate to centralized updater to keep account arithmetic canonical
                    try:
                        # This will update total_bill and balance and persist
                        self.update_account_balance(account.get('name',''), float(bill_amount or 0), 'bill')
                    except Exception:
                        # Fallback to older behavior if updater fails
                        try:
                            if 'total_bill' not in account:
                                account['total_bill'] = 0
                            account['total_bill'] = float(account.get('total_bill',0) or 0) + float(bill_amount or 0)
                            account['balance'] = float(account.get('balance',0) or 0) + float(bill_amount or 0)
                            with open(accounts_file, 'w', encoding='utf-8') as f:
                                json.dump(accounts, f, indent=4, ensure_ascii=False)
                        except Exception:
                            logger.exception('Failed saving accounts in fallback bill post')
                    found = True
                    break
            except Exception:
                # If any error occurs during matching, try name-only match
                try:
                    if normalize_name(account.get('name','')) == normalize_name(customer_name):
                        if 'total_bill' not in account:
                            account['total_bill'] = 0
                        try:
                            # Delegate to centralized updater to keep account arithmetic canonical
                            # (this will update total_bill and balance appropriately)
                            self.update_account_balance(account.get('name',''), float(bill_amount or 0), 'bill')
                        except Exception:
                            # Fallback to older behavior if updater fails
                            account['total_bill'] = float(account.get('total_bill',0) or 0) + float(bill_amount or 0)
                            account['balance'] = float(account.get('balance',0) or 0) + float(bill_amount or 0)
                            try:
                                with open(accounts_file, 'w', encoding='utf-8') as f:
                                    json.dump(accounts, f, indent=4, ensure_ascii=False)
                            except Exception:
                                logger.exception('Failed saving accounts in fallback bill post')
                        found = True
                        break
                except Exception:
                    continue

        # If not found and caller allows it, create a new customer account so the sale can be posted
        if not found and create_if_missing and customer_name and customer_name.strip():
            try:
                new_account = {
                    'name': customer_name.strip(),
                    'phone': phone if phone else '',
                    'type': 'Customer',
                    'balance': float(bill_amount or 0),
                    'total_bill': float(bill_amount or 0),
                    'total_paid': 0.0,
                    'color': (random.random(), random.random(), random.random(), 1)
                }
                accounts.append(new_account)
                with open(accounts_file, 'w', encoding='utf-8') as f:
                    json.dump(accounts, f, indent=4, ensure_ascii=False)
                logger.info(f"Created new account for {customer_name} and posted bill amount")
            except Exception:
                logger.exception('Failed to create new account when posting bill')
    
    def update_account_balance(self, account_name, amount, transaction_type):
        """Update account totals and balance.
        transaction_type: 'bill' or 'payment' (or other strings). Matching is done by phone (preferred) or normalized name.
        """
        accounts_file = 'accounts.json'
        accounts = []
        if os.path.exists(accounts_file):
            try:
                with open(accounts_file, 'r', encoding='utf-8') as f:
                    accounts = json.load(f)
            except Exception:
                accounts = []

        target_phone = normalize_phone(account_name) if account_name else ''
        target_name_norm = normalize_name(account_name or '')

        updated = False
        for account in accounts:
            try:
                acc_phone = normalize_phone(account.get('phone','')) if account.get('phone') else ''
                acc_name_norm = normalize_name(account.get('name',''))
                if target_phone and acc_phone and acc_phone == target_phone:
                    match = True
                elif acc_name_norm and target_name_norm and acc_name_norm == target_name_norm:
                    match = True
                else:
                    match = False
                if not match:
                    continue

                # Ensure numeric fields exist
                account['total_bill'] = float(account.get('total_bill', 0) or 0)
                account['total_paid'] = float(account.get('total_paid', 0) or 0)
                account['balance'] = float(account.get('balance', 0) or 0)

                ttype = str(transaction_type).strip().lower()
                if ttype in ('bill', 'customer', 'sale', 'customer_bill') or (str(transaction_type).strip() == 'Customer'):
                    # New bill: increases total_bill and balance
                    account['total_bill'] += float(amount or 0)
                    account['balance'] += float(amount or 0)
                elif ttype in ('payment', 'payments'):
                    # Payment: increase total_paid and decrease balance (never negative; track advance)
                    account['total_paid'] += float(amount or 0)
                    remaining = float(account.get('total_bill', 0) or 0) - float(account.get('total_paid', 0) or 0)
                    if remaining <= 0:
                        account['balance'] = 0.0
                        account['advance'] = float(abs(remaining))
                    else:
                        account['balance'] = float(remaining)
                        account['advance'] = float(account.get('advance', 0) or 0)
                else:
                    # Unknown transaction type: treat as bill by default
                    account['total_bill'] += float(amount or 0)
                    account['balance'] += float(amount or 0)

                updated = True
                break
            except Exception:
                continue

        if updated:
            try:
                with open(accounts_file, 'w', encoding='utf-8') as f:
                    json.dump(accounts, f, indent=4, ensure_ascii=False)
                logger.info('Account balance updated successfully')
            except Exception as e:
                logger.exception(f'Error saving accounts after update: {e}')

        # Refresh UI list if present
        try:
            self.load_accounts()
        except Exception:
            pass
    
    def export_transactions_to_excel(self):
        # Export transactions to Excel file
        transactions_file = 'transactions.json'
        transactions = []
        
        # Load transactions from file if it exists
        if os.path.exists(transactions_file):
            try:
                with open(transactions_file, 'r') as f:
                    transactions = json.load(f)
            except:
                transactions = []
        
        # Create a new Excel workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "Transactions"
        
        # Define headers
        headers = ["BillNo", "Date", "Year", "Month", "Type", "Category", "Name", "Phone", "Total", "Commission", "NetTotal", "Status"]
        
        # Write headers to the first row
        for col_num, header in enumerate(headers, 1):
            ws.cell(row=1, column=col_num, value=header)
        
        # Write transaction data
        for row_num, transaction in enumerate(transactions, 2):
            # Extract date components
            date_str = transaction.get('date', '')
            date_obj = datetime.strptime(date_str, "%Y-%m-%d %H:%M:%S") if date_str else datetime.now()
            year = date_obj.year
            month = date_obj.month
            
            # Determine transaction type
            bill_type = transaction.get('bill_type', 'Customer')
            if bill_type == 'Customer':
                trans_type = 'Customer'
            elif bill_type == 'Purchaser':
                trans_type = 'Purchase'
            else:
                trans_type = 'Payment'
            
            # Write transaction data
            ws.cell(row=row_num, column=1, value=transaction.get('bill_no', ''))
            ws.cell(row=row_num, column=2, value=date_str)
            ws.cell(row=row_num, column=3, value=year)
            ws.cell(row=row_num, column=4, value=month)
            ws.cell(row=row_num, column=5, value=trans_type)
            ws.cell(row=row_num, column=6, value=transaction.get('category', ''))
            ws.cell(row=row_num, column=7, value=transaction.get('party_name', ''))
            ws.cell(row=row_num, column=8, value=transaction.get('phone', ''))
            ws.cell(row=row_num, column=9, value=transaction.get('total', 0))
            ws.cell(row=row_num, column=10, value=transaction.get('total_commission', 0))
            ws.cell(row=row_num, column=11, value=transaction.get('net_total', 0))
            ws.cell(row=row_num, column=12, value=transaction.get('status', 'Pending'))
        
        # Save the Excel file
        excel_path = f"transactions_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        try:
            wb.save(excel_path)
            logger.info(f"Transactions exported to {excel_path}")
        except Exception as e:
            logger.error(f"Error exporting transactions to Excel: {e}")
            self.show_error(f"Error exporting transactions to Excel: {e}")
            return None
        
        return excel_path
    
    def get_account_balance(self, customer_name):
        # Compute account balance as Total Paid - Total Billed using transaction/payment history
        try:
            total_bill, total_paid = compute_account_totals(customer_name, None)
            # Return remaining due (never negative). If customer overpaid, report 0.
            return float(max(0.0, (total_bill or 0) - (total_paid or 0)))
        except Exception:
            return 0
    
    def check_customer_account_exists(self, customer_name, phone=None):
        # Check if customer account exists. Prefer phone-based lookup when phone provided.
        accounts_file = 'accounts.json'
        accounts = []

        # Load existing accounts if file exists
        if os.path.exists(accounts_file):
            try:
                with open(accounts_file, 'r', encoding='utf-8') as f:
                    accounts = json.load(f)
            except Exception:
                accounts = []

        phone_norm = normalize_phone(phone) if phone else ''
        name_norm = normalize_name(customer_name)
        # Find the customer's account
        for account in accounts:
            try:
                if phone_norm and normalize_phone(account.get('phone','')) == phone_norm:
                    return True
            except Exception:
                pass
            try:
                if normalize_name(account.get('name','')) == name_norm and name_norm:
                    return True
            except Exception:
                continue
        return False
    
    def save_and_print(self):
        if not self.items:
            self.show_error(TRANSLATIONS[self.current_language]['no_items_to_save'])
            return
        
        if not hasattr(self, 'ids'):
            return
            
        self.current_bill_date = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        # Get bill details
        bill_type = self.ids.bill_type_spinner.text
        category = self.ids.category_spinner.text
        party_name = self.ids.party_name_input.text
        phone = self.ids.phone_input.text
        
        # Validate inputs
        self.current_bill_date = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        if not party_name:
            self.show_error(TRANSLATIONS[self.current_language]['please_enter_customer_party_name'])
            return
        
        # Prepare bill data
        bill_data = {
            'bill_no': self.bill_no,
            'date': self.current_bill_date,
            'bill_type': bill_type,
            'category': category,
            'party_name': party_name,
            'phone': phone,
            'items': self.items,
            'total': self.total,
            'total_commission': self.total_commission,
            'net_total': self.net_total
        }
        
        def _perform_save():
            """Inner helper that actually records the transaction and shows the PDF/confirmation.
            This is invoked after any account creation decision is made."""
            try:
                # If phone provided and account exists, prefer stored account name
                if phone and normalize_phone(phone):
                    acct = get_account_by_phone(phone)
                    if acct:
                        bill_data['party_name'] = acct.get('name', bill_data['party_name'])

                # Get previous balance
                previous_balance = self.get_account_balance(bill_data['party_name'])

                # Record the transaction (for both white and black bills) with status "Pending"
                self.record_transaction(bill_data, status="Pending")

                # Get account balance (use updated party_name)
                account_balance = self.get_account_balance(bill_data['party_name'])
                bill_data['previous_balance'] = previous_balance
                bill_data['account_balance'] = account_balance
                bill_data['current_bill_date'] = self.current_bill_date

                # For White Bill, generate and save PDF
                if category == "White Bill (Record in Excel)":
                    # Generate PDF
                    pdf = FPDF()
                    pdf.add_page()
                    self.generate_pdf_content(pdf, bill_data)

                    # Add account balance to PDF
                    pdf.set_font("Arial", 'B', 12)
                    pdf.cell(0, 10, txt=f"Previous Balance: Rs. {previous_balance:.2f}", ln=True, align='R')
                    pdf.cell(0, 10, txt=f"Current Bill: Rs. {self.net_total:.2f}", ln=True, align='R')
                    pdf.cell(0, 10, txt=f"Total Balance: Rs. {account_balance:.2f}", ln=True, align='R')

                    # Save the PDF
                    pdf_path = f"bills/{bill_data['bill_no']}.pdf"
                    try:
                        pdf.output(pdf_path)
                        logger.info(f"PDF saved to {pdf_path}")
                    except Exception as e:
                        logger.error(f"Error saving PDF: {e}")
                        self.show_error(f"Error saving PDF: {e}")
                        return

                    # Compact success popup: offer Open PDF / Print / Close
                    def _open_pdf(instance=None):
                        try:
                            self.open_print_preview(pdf_path)
                        except Exception:
                            logger.exception('Failed to open PDF')

                    def _print_pdf(instance=None):
                        try:
                            safe_open_or_print(pdf_path, do_print=True, owner=self)
                        except Exception:
                            logger.exception('Failed to print PDF')

                    content = BoxLayout(orientation='vertical', spacing=dp(8), padding=dp(8))
                    content.add_widget(Label(text='Saved successfully', halign='center', color=(0.1,0.6,0.1,1)))

                    btns = BoxLayout(size_hint_y=None, height=dp(44), spacing=dp(8))
                    open_btn = Button(text='Open PDF', background_color=(0.2,0.6,0.9,1))
                    print_btn = Button(text='Print', background_color=(0.2,0.7,0.2,1))
                    close_btn = Button(text='Close', background_color=(0.7,0.2,0.2,1))
                    btns.add_widget(open_btn)
                    btns.add_widget(print_btn)
                    btns.add_widget(close_btn)
                    content.add_widget(btns)

                    popup = Popup(title=TRANSLATIONS[self.current_language]['bill_saved'], content=content,
                                  size_hint=(None, None), size=(dp(340), dp(140)))
                    open_btn.bind(on_release=lambda inst: (_open_pdf(inst), popup.dismiss()))
                    print_btn.bind(on_release=lambda inst: (_print_pdf(inst), popup.dismiss()))
                    close_btn.bind(on_release=lambda inst: popup.dismiss())
                    popup.open()
                else:  # Black Bill
                    # Compact confirmation for recorded (black) bill
                    content = BoxLayout(orientation='vertical', spacing=dp(8), padding=dp(8))
                    content.add_widget(Label(text='Recorded successfully', halign='center', color=(0,0,0,1)))
                    btn = Button(text='Close', size_hint_y=None, height=dp(40), background_color=(0.2,0.6,0.9,1))
                    content.add_widget(btn)
                    popup = Popup(title=TRANSLATIONS[self.current_language]['bill_recorded'], content=content,
                                  size_hint=(None, None), size=(dp(320), dp(130)))
                    btn.bind(on_release=popup.dismiss)
                    popup.open()

                # Reset form after saving
                self.new_bill()
            except Exception as e:
                logger.error(f"Error saving bill: {e}")
                self.show_error(f"Error saving bill: {e}")

        # If account does not exist, ask user whether to create one first (so we don't auto-create during record)
        try:
            acct_exists = self.check_customer_account_exists(bill_data.get('party_name',''))
        except Exception:
            acct_exists = False

        if not acct_exists:
            # Ask user whether to create an account for this customer before saving
            content = BoxLayout(orientation='vertical', spacing=dp(12), padding=dp(12))
            content.add_widget(Label(text=f"Do you want to create an account for {bill_data.get('party_name','')}?", halign='center'))
            btns = BoxLayout(size_hint_y=None, height=dp(48), spacing=dp(8))
            yes = Button(text='Yes', background_color=(0.2,0.7,0.2,1), color=(1,1,1,1))
            no = Button(text='No', background_color=(0.7,0.2,0.2,1), color=(1,1,1,1))
            btns.add_widget(yes)
            btns.add_widget(no)
            content.add_widget(btns)
            popup = Popup(title=TRANSLATIONS[self.current_language]['create_account'], content=content, size_hint=(None,None), size=(dp(420), dp(150)))

            def _on_yes(inst):
                popup.dismiss()
                # Create account immediately with the bill amount
                try:
                    accounts_file = 'accounts.json'
                    accounts = []
                    if os.path.exists(accounts_file):
                        try:
                            with open(accounts_file, 'r', encoding='utf-8') as f:
                                accounts = json.load(f)
                        except Exception:
                            accounts = []
                    phone_norm = normalize_phone(phone) if phone else ''
                    exists = False
                    created_acc = None
                    for acc in accounts:
                        if (phone_norm and normalize_phone(acc.get('phone','')) == phone_norm) or normalize_name(acc.get('name','')) == normalize_name(bill_data.get('party_name','')):
                            exists = True
                            created_acc = acc
                            break
                    if not exists:
                        bal = float(self.net_total or 0.0)
                        new_account = {
                            'name': bill_data.get('party_name',''),
                            'phone': phone if phone else '',
                            'type': 'Customer',
                            'balance': bal,
                            'total_bill': bal,
                            'total_paid': 0.0,
                            'color': (random.random(), random.random(), random.random(), 1)
                        }
                        accounts.append(new_account)
                        created_acc = new_account
                        try:
                            with open(accounts_file, 'w', encoding='utf-8') as f:
                                json.dump(accounts, f, indent=4, ensure_ascii=False)
                        except Exception:
                            logger.exception('Failed saving new account')
                except Exception:
                    logger.exception('Failed creating account on user confirmation')
                # Now proceed to perform the save/recording
                _perform_save()

            def _on_no(inst):
                popup.dismiss()
                # Proceed without creating account
                _perform_save()

            yes.bind(on_release=_on_yes)
            no.bind(on_release=_on_no)
            popup.open()
        else:
            # Account already exists; just perform save
            _perform_save()
    
    def prompt_create_account(self, customer_name, phone, amount=None):
        # Create a popup to ask if the user wants to create an account for the customer
        content = BoxLayout(orientation='vertical', spacing=dp(15), padding=dp(15))
        
        # Add message
        message = Label(
            text=f"Do you want to create an account for {customer_name}?",
            halign='center',
            valign='middle',
            color=(0, 0, 0, 1),
            bold=True,
            font_size='18sp'
        )
        content.add_widget(message)
        
        # Add buttons
        button_layout = BoxLayout(orientation='horizontal', spacing=dp(10), size_hint_y=None, height=dp(50))
        
        no_btn = Button(
            text='No',
            background_color=(0.7, 0.2, 0.2, 1),
            color=(1, 1, 1, 1),
            bold=True
        )
        button_layout.add_widget(no_btn)
        
        yes_btn = Button(
            text='Yes',
            background_color=(0.2, 0.7, 0.2, 1),
            color=(1, 1, 1, 1),
            bold=True
        )
        button_layout.add_widget(yes_btn)
        
        content.add_widget(button_layout)
        
        # Create the popup
        popup = Popup(
            title=TRANSLATIONS[self.current_language]['create_account'],
            title_size='20sp',
            content=content,
            size_hint=(None, None),
            size=(dp(400), dp(200)),
            separator_height=2
        )
        
        # Define button actions
        def on_no(instance):
            popup.dismiss()
        
        def on_yes(instance):
            popup.dismiss()
            # Create the account immediately (if not exists), then switch to accounts and show balance
            try:
                accounts_file = 'accounts.json'
                accounts = []
                if os.path.exists(accounts_file):
                    try:
                        with open(accounts_file, 'r', encoding='utf-8') as f:
                            accounts = json.load(f)
                    except Exception:
                        accounts = []

                phone_norm = normalize_phone(phone) if phone else ''
                exists = False
                for acc in accounts:
                    if (phone_norm and normalize_phone(acc.get('phone','')) == phone_norm) or normalize_name(acc.get('name','')) == normalize_name(customer_name):
                        exists = True
                        created_acc = acc
                        break

                if not exists:
                    # Initialize account with provided amount (if any) so the sale can be posted correctly
                    bal = float(amount or 0.0)
                    new_account = {
                        'name': customer_name,
                        'phone': phone if phone else '',
                        'type': 'Customer',
                        'balance': bal,
                        'total_bill': bal,
                        'total_paid': 0.0,
                        'color': (random.random(), random.random(), random.random(), 1)
                    }
                    accounts.append(new_account)
                    created_acc = new_account
                    try:
                        with open(accounts_file, 'w', encoding='utf-8') as f:
                            json.dump(accounts, f, indent=4, ensure_ascii=False)
                    except Exception:
                        logger.exception('Failed saving new account')

                # Switch to accounts screen and populate the small form and history
                accounts_screen = self.manager.get_screen('accounts')
                if hasattr(accounts_screen, 'ids'):
                    accounts_screen.ids.customer_name_input.text = created_acc.get('name','')
                    accounts_screen.ids.phone_input.text = created_acc.get('phone','')
                    accounts_screen.ids.balance_input.text = f"{created_acc.get('balance',0):.2f}"
                    # Refresh the small history and account list
                    try:
                        accounts_screen.load_accounts()
                        # Also trigger the phone lookup to populate history area
                        try:
                            accounts_screen.check_account_by_phone(accounts_screen.ids.phone_input)
                        except Exception:
                            pass
                    except Exception:
                        logger.exception('Failed to refresh accounts screen after creating account')

                self.manager.current = 'accounts'
            except Exception:
                logger.exception('prompt_create_account on_yes failed')
        
        no_btn.bind(on_press=on_no)
        yes_btn.bind(on_press=on_yes)
        
        popup.open()
    
    def open_print_preview(self, pdf_path):
        # Open the PDF with the system's default viewer
        try:
            safe_open_or_print(pdf_path, do_print=False, owner=self)
            
            self.show_info(TRANSLATIONS[self.current_language]['print_preview_opened'])
        except Exception as e:
            logger.error(f"Error opening print preview: {e}")
            self.show_error(f"Error opening print preview: {e}")
    
    def direct_print(self):
        if not self.items:
            self.show_error(TRANSLATIONS[self.current_language]['no_items_to_print'])
            return
        
        if not hasattr(self, 'ids'):
            return
            
        # Get bill details
        bill_type = self.ids.bill_type_spinner.text
        category = self.ids.category_spinner.text
        party_name = self.ids.party_name_input.text
        phone = self.ids.phone_input.text
        
        # Validate inputs
        if not party_name:
            self.show_error(TRANSLATIONS[self.current_language]['please_enter_customer_party_name'])
            return
        
        # Prepare bill data
        bill_data = {
            'bill_no': self.bill_no,
            'date': self.current_bill_date,
            'bill_type': bill_type,
            'category': category,
            'party_name': party_name,
            'phone': phone,
            'items': self.items,
            'total': self.total,
            'total_commission': self.total_commission,
            'net_total': self.net_total
        }
        
        try:
            # If phone provided and account exists, prefer stored account name
            if phone and normalize_phone(phone):
                acct = get_account_by_phone(phone)
                if acct:
                    bill_data['party_name'] = acct.get('name', bill_data['party_name'])

            def _perform_print():
                try:
                    # Get previous balance
                    previous_balance = self.get_account_balance(bill_data['party_name'])

                    # Record the transaction (for both white and black bills) with status "Pending"
                    self.record_transaction(bill_data, status="Pending")

                    bill_data['previous_balance'] = previous_balance
                    bill_data['account_balance'] = previous_balance + self.net_total
                    bill_data['current_bill_date'] = self.current_bill_date

                    # Create a temporary PDF file
                    with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as temp_pdf:
                        temp_pdf_path = temp_pdf.name

                    # Generate PDF to the temporary file
                    pdf = FPDF()
                    pdf.add_page()
                    self.generate_pdf_content(pdf, bill_data)

                    # Add account balance to PDF
                    pdf.set_font("Arial", 'B', 12)
                    pdf.cell(0, 10, txt=f"Previous Balance: Rs. {previous_balance:.2f}", ln=True, align='R')
                    pdf.cell(0, 10, txt=f"Current Bill: Rs. {self.net_total:.2f}", ln=True, align='R')
                    pdf.cell(0, 10, txt=f"Total Balance: Rs. {previous_balance + self.net_total:.2f}", ln=True, align='R')

                    pdf.output(temp_pdf_path)

                    # Print the PDF (platform-specific)
                    safe_open_or_print(temp_pdf_path, do_print=True, owner=self)

                    # Show success message
                    self.show_info(TRANSLATIONS[self.current_language]['bill_sent_to_printer'])

                    # Schedule the temporary file to be deleted after a delay
                    Clock.schedule_once(lambda dt: os.unlink(temp_pdf_path), 5)

                    # Reset form after saving
                    self.new_bill()
                except Exception as e:
                    logger.error(f"Error printing bill: {e}")
                    self.show_error(f"Error printing bill: {e}")

            # If account does not exist, ask user whether to create one first
            try:
                acct = None
                if phone and normalize_phone(phone):
                    acct = get_account_by_phone(phone)
                acct_exists = acct or self.check_customer_account_exists(bill_data['party_name'])
            except Exception:
                acct_exists = False

            if not acct_exists:
                content = BoxLayout(orientation='vertical', spacing=dp(12), padding=dp(12))
                content.add_widget(Label(text=f"Do you want to create an account for {bill_data.get('party_name','')}?", halign='center'))
                btns = BoxLayout(size_hint_y=None, height=dp(48), spacing=dp(8))
                yes = Button(text='Yes', background_color=(0.2,0.7,0.2,1), color=(1,1,1,1))
                no = Button(text='No', background_color=(0.7,0.2,0.2,1), color=(1,1,1,1))
                btns.add_widget(yes)
                btns.add_widget(no)
                content.add_widget(btns)
                popup = Popup(title=TRANSLATIONS[self.current_language]['create_account'], content=content, size_hint=(None,None), size=(dp(420), dp(150)))

                def _on_yes(inst):
                    popup.dismiss()
                    # Create account immediately with bill amount
                    try:
                        accounts_file = 'accounts.json'
                        accounts = []
                        if os.path.exists(accounts_file):
                            try:
                                with open(accounts_file, 'r', encoding='utf-8') as f:
                                    accounts = json.load(f)
                            except Exception:
                                accounts = []
                        phone_norm = normalize_phone(phone) if phone else ''
                        exists = False
                        for acc in accounts:
                            if (phone_norm and normalize_phone(acc.get('phone','')) == phone_norm) or normalize_name(acc.get('name','')) == normalize_name(bill_data.get('party_name','')):
                                exists = True
                                break
                        if not exists:
                            bal = float(self.net_total or 0.0)
                            new_account = {
                                'name': bill_data.get('party_name',''),
                                'phone': phone if phone else '',
                                'type': 'Customer',
                                'balance': bal,
                                'total_bill': bal,
                                'total_paid': 0.0,
                                'color': (random.random(), random.random(), random.random(), 1)
                            }
                            accounts.append(new_account)
                            try:
                                with open(accounts_file, 'w', encoding='utf-8') as f:
                                    json.dump(accounts, f, indent=4, ensure_ascii=False)
                            except Exception:
                                logger.exception('Failed saving new account')
                    except Exception:
                        logger.exception('Failed creating account on user confirmation')
                    _perform_print()

                def _on_no(inst):
                    popup.dismiss()
                    _perform_print()

                yes.bind(on_release=_on_yes)
                no.bind(on_release=_on_no)
                popup.open()
            else:
                _perform_print()
            
        except Exception as e:
            logger.error(f"Error printing bill: {e}")
            self.show_error(f"Error printing bill: {e}")
    
    def open_accounts_manager(self):
        # Switch to accounts screen
        self.manager.current = 'accounts'
    
    def open_transactions_viewer(self):
        # Switch to transactions screen
        self.manager.current = 'transactions'
    
    def show_error(self, message):
        # Show error popup
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(10))
        content.add_widget(Label(text=message, halign='center', valign='middle', color=(0, 0, 0, 1)))
        
        close_btn = Button(text='OK (Esc)', size_hint_y=None, height=dp(40), 
                          background_color=(0.7, 0.2, 0.2, 1),  # Red background
                          color=(1, 1, 1, 1))  # White text
        content.add_widget(close_btn)
        
        popup = Popup(
            title=TRANSLATIONS[self.current_language]['error'],
            content=content,
            size_hint=(None, None),
            size=(dp(300), dp(150))
        )
        
        close_btn.bind(on_press=popup.dismiss)
        popup.open()
    
    def show_info(self, message):
        # Show info popup
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(10))
        content.add_widget(Label(text=message, halign='center', valign='middle', color=(0, 0, 0, 1)))
        
        close_btn = Button(text='OK (Esc)', size_hint_y=None, height=dp(40), 
                          background_color=(0.2, 0.6, 0.9, 1),  # Blue background
                          color=(1, 1, 1, 1))  # White text
        content.add_widget(close_btn)
        
        popup = Popup(
            title=TRANSLATIONS[self.current_language]['information'],
            content=content,
            size_hint=(None, None),
            size=(dp(300), dp(150))
        )
        
        close_btn.bind(on_press=popup.dismiss)
        popup.open()
    
    def update_language_ui(self):
        # Update UI elements with current language safely (fallback to English)
        if hasattr(self, 'ids'):
            en = TRANSLATIONS.get('en', {})
            tr = TRANSLATIONS.get(self.current_language, en)

            # Update labels and buttons with guarded lookups
            if hasattr(self.ids, 'bill_details_label'):
                self.ids.bill_details_label.text = tr.get('bill_details', en.get('bill_details', 'Bill Details'))
            if hasattr(self.ids, 'add_item_label'):
                self.ids.add_item_label.text = tr.get('add_item', en.get('add_item', 'Add Item'))
            if hasattr(self.ids, 'item_label'):
                self.ids.item_label.text = tr.get('item', en.get('item', 'Item'))
            if hasattr(self.ids, 'rate_label'):
                self.ids.rate_label.text = tr.get('rate', en.get('rate', 'Rate'))
            if hasattr(self.ids, 'quantity_label'):
                self.ids.quantity_label.text = tr.get('quantity', en.get('quantity', 'Quantity'))
            if hasattr(self.ids, 'commission_label'):
                self.ids.commission_label.text = tr.get('commission', en.get('commission', 'Commission'))
            if hasattr(self.ids, 'account_manager_btn'):
                self.ids.account_manager_btn.text = tr.get('account_manager', en.get('account_manager', 'Account Manager'))
            if hasattr(self.ids, 'view_transactions_btn'):
                self.ids.view_transactions_btn.text = tr.get('view_transactions', en.get('view_transactions', 'View Transactions'))
            if hasattr(self.ids, 'remove_last_item_btn'):
                self.ids.remove_last_item_btn.text = tr.get('remove_last_item', en.get('remove_last_item', 'Remove Last Item'))
            if hasattr(self.ids, 'new_bill_btn'):
                self.ids.new_bill_btn.text = tr.get('new_bill', en.get('new_bill', 'New Bill'))
            if hasattr(self.ids, 'save_print_btn'):
                self.ids.save_print_btn.text = tr.get('save_print', en.get('save_print', 'Save & Print'))
            if hasattr(self.ids, 'direct_print_btn'):
                self.ids.direct_print_btn.text = tr.get('direct_print', en.get('direct_print', 'Direct Print'))
            if hasattr(self.ids, 'exit_app_btn'):
                self.ids.exit_app_btn.text = tr.get('exit_app', en.get('exit_app', 'Exit App'))
            if hasattr(self.ids, 'bill_preview_label'):
                self.ids.bill_preview_label.text = tr.get('bill_preview', en.get('bill_preview', 'Bill Preview'))
            if hasattr(self.ids, 'item_header_label'):
                self.ids.item_header_label.text = tr.get('item_header', en.get('item_header', 'Item'))
            if hasattr(self.ids, 'quantity_header_label'):
                self.ids.quantity_header_label.text = tr.get('quantity_header', en.get('quantity_header', 'Quantity'))
            if hasattr(self.ids, 'rate_header_label'):
                self.ids.rate_header_label.text = tr.get('rate_header', en.get('rate_header', 'Rate'))
            if hasattr(self.ids, 'comm_header_label'):
                self.ids.comm_header_label.text = tr.get('comm_header', en.get('comm_header', 'Comm'))
            if hasattr(self.ids, 'amount_header_label'):
                self.ids.amount_header_label.text = tr.get('amount_header', en.get('amount_header', 'Amount'))
            if hasattr(self.ids, 'total_label'):
                self.ids.total_label.text = tr.get('total', en.get('total', 'Total'))
            if hasattr(self.ids, 'total_commission_label'):
                self.ids.total_commission_label.text = tr.get('total_commission', en.get('total_commission', 'Total Commission'))
            if hasattr(self.ids, 'net_total_label'):
                self.ids.net_total_label.text = tr.get('net_total', en.get('net_total', 'Net Total'))
            if hasattr(self.ids, 'ai_suggestions_label'):
                self.ids.ai_suggestions_label.text = tr.get('ai_suggestions', en.get('ai_suggestions', 'AI Suggestions'))

            # Update spinner values
            if hasattr(self.ids, 'bill_type_spinner'):
                self.ids.bill_type_spinner.values = [tr.get('customer', en.get('customer', 'Customer')), tr.get('purchaser', en.get('purchaser', 'Purchaser'))]
            if hasattr(self.ids, 'category_spinner'):
                self.ids.category_spinner.values = [tr.get('white_bill', en.get('white_bill', 'White Bill (Record in Excel)')), tr.get('black_bill', en.get('black_bill', 'Black Bill (Only Transaction)'))]

            # Safely adjust spinner displayed text if it matches known values
            hi = TRANSLATIONS.get('hi', {})
            if hasattr(self.ids, 'bill_type_spinner'):
                if self.ids.bill_type_spinner.text in [en.get('customer', 'Customer'), hi.get('customer', 'हिंदी')]:
                    self.ids.bill_type_spinner.text = tr.get('customer', en.get('customer', 'Customer'))
                elif self.ids.bill_type_spinner.text in [en.get('purchaser', 'Purchaser'), hi.get('purchaser', 'खरीदार')]:
                    self.ids.bill_type_spinner.text = tr.get('purchaser', en.get('purchaser', 'Purchaser'))

            if hasattr(self.ids, 'category_spinner'):
                if self.ids.category_spinner.text in [en.get('white_bill', 'White Bill (Record in Excel)'), hi.get('white_bill', 'White Bill (Record in Excel)')]:
                    self.ids.category_spinner.text = tr.get('white_bill', en.get('white_bill', 'White Bill (Record in Excel)'))
                elif self.ids.category_spinner.text in [en.get('black_bill', 'Black Bill (Only Transaction)'), hi.get('black_bill', 'Black Bill (Only Transaction)')]:
                    self.ids.category_spinner.text = tr.get('black_bill', en.get('black_bill', 'Black Bill (Only Transaction)'))

class AccountsScreen(Screen):
    current_language = StringProperty('en')  # Default language
    
    def __init__(self, **kwargs):
        super(AccountsScreen, self).__init__(**kwargs)
        self._keyboard = None
        # Create accounts file if it doesn't exist
        if not os.path.exists('accounts.json'):
            try:
                with open('accounts.json', 'w') as f:
                    json.dump([], f)
                logger.info("Created accounts.json file")
            except Exception as e:
                logger.error(f"Error creating accounts.json: {e}")
        # Create payments file if it doesn't exist
        if not os.path.exists('payments.json'):
            try:
                with open('payments.json', 'w') as f:
                    json.dump([], f)
                logger.info("Created payments.json file")
            except Exception as e:
                logger.error(f"Error creating payments.json: {e}")

        # Bind name input check after kv is loaded
        Clock.schedule_once(self.bind_name_input, 0.2)

    def bind_name_input(self, dt):
        # Safely bind to name input if present
        if hasattr(self, 'ids') and hasattr(self.ids, 'customer_name_input'):
            self.ids.customer_name_input.bind(on_text_validate=self.check_account_by_name,
                                               on_text=self.on_name_text)
        if hasattr(self, 'ids') and hasattr(self.ids, 'phone_input'):
            # Bind phone input to lookup by phone
            try:
                self.ids.phone_input.bind(on_text_validate=self.check_account_by_phone,
                                           on_text=lambda inst, val: None)
            except Exception:
                pass

    def on_name_text(self, instance, value):
        # Called while typing; do a lightweight check (no file IO on each keystroke)
        # We'll only perform full check when user stops typing or presses Enter
        return

    def check_account_by_name(self, instance):
        name = instance.text.strip()
        if not name:
            return
        accounts_file = 'accounts.json'
        accounts = []
        if os.path.exists(accounts_file):
            try:
                with open(accounts_file, 'r') as f:
                    accounts = json.load(f)
            except:
                accounts = []

        for acc in accounts:
            if normalize_name(acc.get('name', '')) == normalize_name(name):
                # Found account - populate form and show history
                try:
                    self.ids.phone_input.text = acc.get('phone', '')
                    self.ids.balance_input.text = f"{acc.get('balance', 0):.2f}"
                except Exception:
                    pass
                # Load payment history into the small history area if present
                if hasattr(self.ids, 'account_history_list'):
                    self.ids.account_history_list.clear_widgets()
                    payments_file = 'payments.json'
                    payments = []
                    if os.path.exists(payments_file):
                        try:
                            with open(payments_file, 'r') as f:
                                payments = json.load(f)
                        except:
                            payments = []
                    # Filter payments for this account
                    cust_payments = [p for p in payments if normalize_name(p.get('customer_name','')) == normalize_name(name)]
                    if cust_payments:
                        for p in cust_payments[-10:][::-1]:
                            lbl = Label(text=f"{p.get('date','')} — Rs. {p.get('amount',0):.2f}", size_hint_y=None, height=dp(30))
                            self.ids.account_history_list.add_widget(lbl)
                    else:
                        self.ids.account_history_list.add_widget(Label(text='No history', size_hint_y=None, height=dp(30)))
                return True
        # If not found, clear phone and balance but keep form
        try:
            if hasattr(self.ids, 'phone_input'):
                self.ids.phone_input.text = ''
            if hasattr(self.ids, 'balance_input'):
                self.ids.balance_input.text = '0.00'
            if hasattr(self.ids, 'account_history_list'):
                self.ids.account_history_list.clear_widgets()
                self.ids.account_history_list.add_widget(Label(text='No history', size_hint_y=None, height=dp(30)))
        except Exception:
            pass
        return False

    def check_account_by_phone(self, instance):
        phone = instance.text.strip()
        if not phone:
            return
        acc = get_account_by_phone(phone)
        if acc:
            try:
                self.ids.customer_name_input.text = acc.get('name','')
                self.ids.phone_input.text = acc.get('phone','')
                self.ids.balance_input.text = f"{acc.get('balance',0):.2f}"
            except Exception:
                pass
            # Populate small history area
            if hasattr(self.ids, 'account_history_list'):
                self.ids.account_history_list.clear_widgets()
                payments_file = 'payments.json'
                payments = []
                if os.path.exists(payments_file):
                    try:
                        with open(payments_file, 'r') as f:
                            payments = json.load(f)
                    except:
                        payments = []
                cust_payments = [p for p in payments if normalize_phone(p.get('phone','')) == normalize_phone(phone)]
                if cust_payments:
                    for p in cust_payments[-10:][::-1]:
                        lbl = Label(text=f"{p.get('date','')} — Rs. {p.get('amount',0):.2f}", size_hint_y=None, height=dp(30))
                        self.ids.account_history_list.add_widget(lbl)
                else:
                    self.ids.account_history_list.add_widget(Label(text='No history', size_hint_y=None, height=dp(30)))
            return True
        # not found
        return False
    
    def on_enter(self):
        # Bind keyboard events when the screen becomes active
        if self._keyboard:
            self._keyboard.unbind(on_key_down=self._on_key_down)
        self._keyboard = Window.request_keyboard(self._keyboard_closed, self, 'text')
        if self._keyboard:
            self._keyboard.bind(on_key_down=self._on_key_down)
        self.load_accounts()
        # Update UI with current language
        self.update_language_ui()
    
    def on_leave(self):
        # Unbind keyboard events when the screen is no longer active
        if hasattr(self, '_keyboard') and self._keyboard:
            self._keyboard.unbind(on_key_down=self._on_key_down)
            self._keyboard = None
    
    def _keyboard_closed(self):
        self._keyboard = None
    
    def _on_key_down(self, keyboard, keycode, text, modifiers):
        # Handle keyboard shortcuts
        if keycode[1] == 'escape':  # Esc - Go back
            self.go_back()
            return True
        elif keycode[1] == 'up':  # Up arrow - Scroll up
            self.scroll_up()
            return True
        elif keycode[1] == 'down':  # Down arrow - Scroll down
            self.scroll_down()
            return True
        return False
    
    def scroll_up(self):
        # Scroll up in the accounts list
        if hasattr(self, 'ids') and hasattr(self.ids, 'account_list'):
            scroll_view = self.ids.account_list.parent
            if scroll_view.scroll_y < 1.0:
                # Scroll up by a small increment
                scroll_view.scroll_y = min(1.0, scroll_view.scroll_y + 0.1)
    
    def scroll_down(self):
        # Scroll down in the accounts list
        if hasattr(self, 'ids') and hasattr(self.ids, 'account_list'):
            scroll_view = self.ids.account_list.parent
            if scroll_view.scroll_y > 0.0:
                # Scroll down by a small increment
                scroll_view.scroll_y = max(0.0, scroll_view.scroll_y - 0.1)
    
    def validate_numeric_input(self, input_text, field_name, min_value=0, max_value=None):
        """Validate numeric input and return the float value or show error"""
        try:
            value = float(input_text)
            if value < min_value:
                self.show_error(f"{field_name} must be at least {min_value}")
                return None
            if max_value is not None and value > max_value:
                self.show_error(f"{field_name} must be at most {max_value}")
                return None
            return value
        except ValueError:
            self.show_error(f"Invalid {field_name}. Please enter a valid number.")
            return None
    
    # Note: update_account_balance is implemented earlier (canonical single source of truth).
    # Duplicate older/simple implementations were removed to avoid conflicting logic.
    
    def save_account(self):
        # Get form values
        if not hasattr(self, 'ids'):
            return
            
        customer_name = self.ids.customer_name_input.text
        phone = self.ids.phone_input.text
        balance = self.ids.balance_input.text
        account_type = self.ids.account_type_spinner.text if hasattr(self.ids, 'account_type_spinner') else 'Customer'
        
        # Validate inputs
        if not customer_name:
            self.show_error(TRANSLATIONS[self.current_language]['please_enter_customer_name'])
            return
        
        if not phone:
            self.show_error(TRANSLATIONS[self.current_language]['please_enter_phone_number'])
            return
        
        balance_value = self.validate_numeric_input(balance, "balance")
        if balance_value is None:
            return
        
        # Load existing accounts
        accounts_file = 'accounts.json'
        accounts = []
        if os.path.exists(accounts_file):
            try:
                with open(accounts_file, 'r') as f:
                    accounts = json.load(f)
            except:
                accounts = []
        
        # Check if account already exists by phone (phone numbers must be unique)
        phone_norm = normalize_phone(phone)
        for account in accounts:
            if normalize_phone(account.get('phone','')) == phone_norm:
                self.show_error(TRANSLATIONS[self.current_language]['account_already_exists'])
                return
        
        # Add new account
        new_account = {
            "name": customer_name,
            "phone": phone,
            "type": account_type,  # Add account type
            "balance": balance_value,
            "total_bill": 0,  # Initialize total bill amount
            "total_paid": 0,   # Initialize total paid amount
            "color": (random.random(), random.random(), random.random(), 1)  # Random color
        }
        accounts.append(new_account)
        
        # Save accounts
        try:
            with open(accounts_file, 'w') as f:
                json.dump(accounts, f, indent=4)
            logger.info("Account saved successfully")
        except Exception as e:
            logger.error(f"Error saving account: {e}")
            self.show_error(f"Error saving account: {e}")
            return
        
        # Clear form
        self.ids.customer_name_input.text = ''
        self.ids.phone_input.text = ''
        self.ids.balance_input.text = '0.00'
        
        # Reload accounts list
        self.load_accounts()

        # Show compact confirmation popup with Save PDF / Print options
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(10))
        content.add_widget(Label(text=TRANSLATIONS[self.current_language]['saved_successfully'], size_hint_y=None, height=dp(30)))

        btn_layout = BoxLayout(size_hint_y=None, height=dp(40), spacing=dp(10))
        save_pdf = Button(text='Save PDF', background_color=(0.2,0.6,0.9,1), color=(1,1,1,1))
        print_btn = Button(text='Print', background_color=(0.2,0.7,0.2,1), color=(1,1,1,1))
        close_btn = Button(text='Close', background_color=(0.7,0.2,0.2,1), color=(1,1,1,1))
        btn_layout.add_widget(save_pdf)
        btn_layout.add_widget(print_btn)
        btn_layout.add_widget(close_btn)
        content.add_widget(btn_layout)

        popup = Popup(title=TRANSLATIONS[self.current_language]['information'], content=content, size_hint=(None,None), size=(dp(360), dp(140)), auto_dismiss=False)

        def do_save_pdf(instance):
            # Generate a simple PDF with account details
            try:
                pdf = FPDF()
                pdf.add_page()
                pdf.set_font('Arial', 'B', 14)
                pdf.cell(0,10,txt='Account Details',ln=True,align='C')
                pdf.ln(5)
                pdf.set_font('Arial','',12)
                pdf.cell(0,8,txt=f"Name: {customer_name}",ln=True)
                pdf.cell(0,8,txt=f"Phone: {phone}",ln=True)
                pdf.cell(0,8,txt=f"Balance: Rs. {balance_value:.2f}",ln=True)
                pdf_path = f"accounts/{customer_name.replace(' ','_')}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
                os.makedirs('accounts', exist_ok=True)
                pdf.output(pdf_path)
                popup.dismiss()
                self.show_info(f"Saved to {pdf_path}")
            except Exception as e:
                logger.error(f"Error generating PDF: {e}")
                self.show_error(f"Error generating PDF: {e}")

        def do_print(instance):
            try:
                # Create a temporary PDF then send to default printer
                pdf = FPDF()
                pdf.add_page()
                pdf.set_font('Arial','',12)
                pdf.cell(0,8,txt=f"Name: {customer_name}",ln=True)
                pdf.cell(0,8,txt=f"Phone: {phone}",ln=True)
                pdf.cell(0,8,txt=f"Balance: Rs. {balance_value:.2f}",ln=True)
                with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as tf:
                    tmp_path = tf.name
                pdf.output(tmp_path)
                safe_open_or_print(tmp_path, do_print=True, owner=self)
                popup.dismiss()
                self.show_info(TRANSLATIONS[self.current_language]['bill_sent_to_printer'])
            except Exception as e:
                logger.error(f"Error printing: {e}")
                self.show_error(f"Error printing: {e}")

        save_pdf.bind(on_release=do_save_pdf)
        print_btn.bind(on_release=do_print)
        close_btn.bind(on_release=lambda i: popup.dismiss())

        popup.open()
    
    def load_accounts(self):
        # Clear the current account list
        if not hasattr(self, 'ids') or not hasattr(self.ids, 'account_list'):
            return
            
        # Temporarily hide the list while we rebuild it to avoid visible flicker/blinking
        try:
            self.ids.account_list.opacity = 0
        except Exception:
            pass

        self.ids.account_list.clear_widgets()
        
        accounts_file = 'accounts.json'
        accounts = []
        
        # Load accounts from file if it exists
        if os.path.exists(accounts_file):
            try:
                with open(accounts_file, 'r') as f:
                    accounts = json.load(f)
            except:
                accounts = []
        
        # Add each account to the list
        for i, account in enumerate(accounts):
            # Create a container for the account row
            account_container = BoxLayout(
                orientation='vertical',
                size_hint_y=None,
                height=dp(100),  # Increased height for payment button
                spacing=0,
                padding=0
            )
            
            # Create the main account row
            account_layout = BoxLayout(
                size_hint_y=None,
                height=dp(75),  # Adjusted height
                spacing=dp(5),
                padding=dp(5)
            )
            
            # Set background color for the account row (keep clean white background)
            bg_color = (1, 1, 1, 1)

            with account_layout.canvas.before:
                Color(*bg_color)
                rect = Rectangle(pos=account_layout.pos, size=account_layout.size)
            # No shadow or extra gray line - keep the row clean and white
            account_layout.bind(pos=lambda instance, value: setattr(rect, 'pos', value),
                                size=lambda instance, value: setattr(rect, 'size', value))
            
            # Account name - show only the customer name in the list (no advance/phone)
            name_label = Label(
                text=f"{account['name']}",
                size_hint_x=0.85,
                halign='left',
                valign='middle',
                color=(0, 0, 0, 1),  # Black text for better visibility
                bold=True,
                font_size='18sp'  # Increased font size
            )
            name_label.text_size = (name_label.width, None)
            account_layout.add_widget(name_label)
            # (we intentionally don't show phone or balance in the left listing to avoid phantom advances)
            
            # Add the main layout to the container
            account_container.add_widget(account_layout)
            
            # Add payment button
            payment_button = Button(
                text=TRANSLATIONS[self.current_language]['make_payment'],
                size_hint_y=None,
                height=dp(30),
                background_color=(0.2, 0.6, 0.9, 1),  # Blue background
                color=(1, 1, 1, 1),  # White text
                bold=True,
                font_size='14sp'
            )
            payment_button.bind(on_release=partial(self.show_payment_popup, account))
            account_container.add_widget(payment_button)
            
            # Add a Details button to view account details (BoxLayout doesn't have on_release)
            details_btn = Button(
                text='Details',
                size_hint_y=None,
                height=dp(30),
                size_hint_x=None,
                width=dp(90),
                background_color=(0.4, 0.4, 0.4, 1),
                color=(1,1,1,1)
            )
            details_btn.bind(on_release=partial(self.show_account_details, account))
            account_layout.add_widget(details_btn)
            
            self.ids.account_list.add_widget(account_container)

        # Restore visibility after a short delay so the UI doesn't show an empty state
        try:
            Clock.schedule_once(lambda dt: setattr(self.ids.account_list, 'opacity', 1), 0.02)
        except Exception:
            try:
                self.ids.account_list.opacity = 1
            except Exception:
                pass
    
    def show_account_details(self, account, *args):
        # Switch to account details screen with guarded load
        try:
            account_details_screen = self.manager.get_screen('account_details')
            account_details_screen.load_account_details(account)
            self.manager.current = 'account_details'
        except Exception as e:
            logger.exception(f"Failed to open account details for {account.get('name')}: {e}")
            self.show_error(f"Unable to open account details for {account.get('name')}. See logs.")
    
    def show_payment_popup(self, account, *args):
        # Create a popup to ask for payment amount
        content = BoxLayout(orientation='vertical', spacing=dp(15), padding=dp(15))
        
        # Add payment amount input
        payment_layout = BoxLayout(orientation='vertical', spacing=dp(10))
        payment_layout.add_widget(Label(
            text=f"{TRANSLATIONS[self.current_language]['processing_payment_for']} {account['name']}",
            bold=True,
            font_size='18sp',
            color=(0, 0, 0, 1)
        ))
        payment_layout.add_widget(Label(
            text=f"{TRANSLATIONS[self.current_language]['current_balance']}: Rs. {account['balance']:.2f}",
            font_size='16sp',
            color=(0, 0, 0, 1)
        ))
        
        amount_input = TextInput(
            hint_text=TRANSLATIONS[self.current_language]['enter_payment_amount'],
            multiline=False,
            input_filter='float',
            size_hint_y=None,
            height=dp(40),
            font_size='16sp'
        )
        payment_layout.add_widget(amount_input)
        content.add_widget(payment_layout)
        
        # Add buttons
        button_layout = BoxLayout(orientation='horizontal', spacing=dp(10), size_hint_y=None, height=dp(50))
        
        cancel_btn = Button(
            text=TRANSLATIONS[self.current_language]['cancel'],
            background_color=(0.7, 0.2, 0.2, 1),
            color=(1, 1, 1, 1),
            bold=True
        )
        button_layout.add_widget(cancel_btn)
        
        process_btn = Button(
            text=TRANSLATIONS[self.current_language]['process_payment'],
            background_color=(0.2, 0.7, 0.2, 1),
            color=(1, 1, 1, 1),
            bold=True
        )
        button_layout.add_widget(process_btn)
        content.add_widget(button_layout)
        
        # Create the popup
        popup = Popup(
            title=TRANSLATIONS[self.current_language]['process_payment'],
            title_size='20sp',
            content=content,
            size_hint=(None, None),
            size=(dp(400), dp(250)),
            separator_height=2
        )
        
        # Define button actions
        def cancel_payment(instance):
            popup.dismiss()
        
        def process_payment(instance):
            payment_amount = amount_input.text
            
            if not payment_amount:
                self.show_error(TRANSLATIONS[self.current_language]['please_enter_payment_amount'])
                return
            
            try:
                payment_value = float(payment_amount)
                if payment_value <= 0:
                    self.show_error(TRANSLATIONS[self.current_language]['payment_amount_must_be_greater_than_0'])
                    return
                
                # Close the popup
                popup.dismiss()
                
                # Process the payment
                self.complete_payment(account, payment_value)
                
            except ValueError:
                self.show_error(TRANSLATIONS[self.current_language]['invalid_payment_amount'])
        
        cancel_btn.bind(on_press=cancel_payment)
        process_btn.bind(on_press=process_payment)
        
        popup.open()
    
    def complete_payment(self, account, payment_amount):
        # Use core helper to update account (single source of truth)
        updated_acc = None
        try:
            updated_acc = core.update_account_after_payment(account.get('name',''), account.get('phone',''), payment_amount)
        except Exception:
            # As a fallback, record payment locally if core helper fails
            logger.exception('core.update_account_after_payment failed')
        # Persist the payment via record_payment_transaction (which calls core.record_payment internally)
        # to avoid double-writing the same payment in payments.json.
        # Also record as a transaction so Transaction History updates immediately
        try:
            self.record_payment_transaction(payment_amount, datetime.now().strftime('%Y-%m-%d'))
        except Exception:
            logger.exception('record_payment_transaction failed in complete_payment')

        # Refresh transactions view so history shows the new payment instantly
        try:
            if hasattr(self, 'manager') and self.manager:
                try:
                    tx_screen = self.manager.get_screen('transactions')
                    if hasattr(tx_screen, 'load_transactions'):
                        tx_screen.load_transactions()
                except Exception:
                    logger.exception('Failed to refresh transactions after complete_payment')
        except Exception:
            pass

        # Send exact WhatsApp confirmation template as requested (best-effort).
        try:
            phone = account.get('phone','')
            if phone and normalize_phone(phone):
                # compute remaining balance from updated account (prefer updated_acc)
                remaining_balance = 0.0
                try:
                    if updated_acc:
                        remaining_balance = float(updated_acc.get('balance', 0) or 0)
                    else:
                        if os.path.exists('accounts.json'):
                            with open('accounts.json','r', encoding='utf-8') as f:
                                accts = json.load(f)
                            for a in accts:
                                try:
                                    if normalize_phone(a.get('phone','')) == normalize_phone(phone):
                                        remaining_balance = float(a.get('balance',0) or 0)
                                        break
                                except Exception:
                                    continue
                except Exception:
                    remaining_balance = 0.0

                msg = f"Your payment of ₹{payment_amount:.2f} was received on {datetime.now().strftime('%Y-%m-%d')}. Remaining balance: ₹{remaining_balance:.2f}."

                # Try scheduling via BillingScreen's scheduler if available (Twilio path will be used there)
                try:
                    app = App.get_running_app()
                    if app and hasattr(app, 'sm'):
                        billing = app.sm.get_screen('billing')
                        if hasattr(billing, 'schedule_send_sms'):
                            payload = {
                                'bill_no': f"PAY-{datetime.now().strftime('%Y%m%d%H%M%S')}",
                                'party_name': account.get('name',''),
                                'phone': phone,
                                'net_total': payment_amount,
                                'items': [{'name': 'Payment', 'quantity': 1, 'rate': payment_amount}],
                                'date': datetime.now().strftime('%Y-%m-%d')
                            }
                            billing.schedule_send_sms(phone, payload, delay=2)
                        else:
                            raise Exception('No scheduler on billing screen')
                except Exception:
                    # Fallback: append exact message to outbox and open WhatsApp Web for manual send
                    try:
                        outbox = 'sms_outbox.json'
                        entry = {'to': normalize_phone(phone), 'whatsapp_body': msg, 'timestamp': datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
                        arr = []
                        if os.path.exists(outbox):
                            try:
                                with open(outbox, 'r', encoding='utf-8') as f:
                                    arr = json.load(f)
                            except Exception:
                                arr = []
                        arr.append(entry)
                        with open(outbox, 'w', encoding='utf-8') as f:
                            json.dump(arr, f, ensure_ascii=False, indent=2)
                        try:
                            import webbrowser
                            from urllib.parse import quote_plus
                            wa_text = quote_plus(msg)
                            wa_url = f"https://api.whatsapp.com/send?phone={normalize_phone(phone)}&text={wa_text}"
                            webbrowser.open(wa_url)
                        except Exception:
                            logger.exception('WhatsApp Web fallback failed in complete_payment')
                    except Exception:
                        logger.exception('Failed to write whatsapp outbox in complete_payment')
        except Exception:
            logger.exception('Failed scheduling WhatsApp in complete_payment')
        
        # Generate AI payment summary (guarded) and reload accounts
        try:
            customer_name = account['name']
            total_bill = account.get('total_bill', 0)
            total_paid = account.get('total_paid', 0)
            if ai_assistant and hasattr(ai_assistant, 'generate_payment_summary'):
                ai_summary = ai_assistant.generate_payment_summary(
                    customer_name, payment_amount, total_bill, total_paid
                )
                # Show AI summary popup only if we have something useful
                try:
                    self.show_ai_summary_popup(ai_summary, payment_amount, None)
                except Exception:
                    pass
        except Exception:
            # Don't let AI failures break the payment flow
            logger.exception('AI summary generation failed')

        # Reload the accounts list and update billing balance indicator
        try:
            self.load_accounts()
        except Exception:
            logger.exception('Failed to reload accounts after payment')
        try:
            app = App.get_running_app()
            if app and hasattr(app, 'sm'):
                try:
                    billing_screen = app.sm.get_screen('billing')
                    if hasattr(billing_screen, 'update_balance_indicator'):
                        billing_screen.update_balance_indicator()
                except Exception:
                    pass
        except Exception:
            pass
    
    def record_payment(self, customer_name, phone, amount):
        # Record the payment in the payments file
        payments_file = 'payments.json'
        payments = []
        
        # Load existing payments if file exists
        if os.path.exists(payments_file):
            try:
                with open(payments_file, 'r') as f:
                    payments = json.load(f)
            except:
                payments = []
        
        # Add new payment
        new_payment = {
            "customer_name": customer_name,
            "phone": phone,
            "amount": amount,
            "date": datetime.now().strftime("%Y-%m-%d")
        }
        payments.append(new_payment)
        
        # Save payments
        try:
            with open(payments_file, 'w') as f:
                json.dump(payments, f, indent=4)
            logger.info("Payment recorded successfully")
        except Exception as e:
            logger.error(f"Error recording payment: {e}")
            self.show_error(f"Error recording payment: {e}")
    
    def show_ai_summary_popup(self, summary, payment_amount=None, bill_no=None):
        # Show AI summary popup with 3D effect and enhanced payment details
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(10))
        
        # Add AI icon
        ai_icon_layout = BoxLayout(
            size_hint_y=None,
            height=dp(50),
            spacing=dp(10)
        )
        
        # Create AI icon using canvas with 3D effect
        ai_icon = BoxLayout(
            size_hint=(None, None),
            size=(dp(40), dp(40)),
            pos_hint={'center_x': 0.5}
        )
        
        with ai_icon.canvas.before:
            Color(0.2, 0.6, 0.9, 1)  # Blue color for AI icon
            Ellipse(pos=ai_icon.pos, size=ai_icon.size)
            # Add 3D effect
            Color(0, 0, 0, 0.2)
            shadow = Ellipse(pos=(ai_icon.x+2, ai_icon.y-2), size=ai_icon.size)
        
        ai_icon_layout.add_widget(ai_icon)
        ai_icon_layout.add_widget(Label(
            text=TRANSLATIONS[self.current_language]['ai_generated_payment_summary'],
            bold=True,
            font_size='20sp',
            color=(0.2, 0.6, 0.9, 1)
        ))
        
        content.add_widget(ai_icon_layout)
        
        # Add payment details if available
        if payment_amount is not None and bill_no is not None:
            payment_details = BoxLayout(
                orientation='vertical',
                size_hint_y=None,
                height=dp(60),
                spacing=dp(5)
            )
            
            with payment_details.canvas.before:
                Color(0.95, 0.95, 0.95, 1)  # Light gray background
                rect = Rectangle(pos=payment_details.pos, size=payment_details.size)
            payment_details.bind(pos=lambda instance, value: setattr(rect, 'pos', value),
                              size=lambda instance, value: setattr(rect, 'size', value))
            
            payment_details.add_widget(Label(
                text=f"{TRANSLATIONS[self.current_language]['payment_amount']}: Rs. {payment_amount:.2f}",
                bold=True,
                color=(0, 0, 0, 1),
                font_size='16sp',
                halign='center'
            ))
            
            payment_details.add_widget(Label(
                text=f"{TRANSLATIONS[self.current_language]['bill_reference']}: {bill_no}",
                bold=True,
                color=(0, 0, 0, 1),
                font_size='16sp',
                halign='center'
            ))
            
            content.add_widget(payment_details)
        
        # Add summary text
        summary_label = Label(
            text=summary,
            halign='left',
            valign='top',
            text_size=(dp(350), None),
            size_hint_y=None,
            height=dp(150),
            color=(0, 0, 0, 1),  # Black text for better visibility
            bold=True,
            font_size='18sp'
        )
        content.add_widget(summary_label)
        
        # Add close button with 3D effect
        close_btn = Button(
            text='Close (Esc)',
            size_hint_y=None,
            height=dp(50),
            background_color=(0.2, 0.6, 0.9, 1),  # Blue background
            color=(1, 1, 1, 1),  # White text
            bold=True,
            font_size='18sp'
        )
        
        # Add 3D effect to button
        with close_btn.canvas.before:
            Color(0, 0, 0, 0.3)
            btn_shadow = Rectangle(pos=(close_btn.x+2, close_btn.y-2), 
                                 size=close_btn.size)
        close_btn.bind(pos=lambda instance, value: setattr(btn_shadow, 'pos', (instance.x+2, instance.y-2)),
                     size=lambda instance, value: setattr(btn_shadow, 'size', instance.size))
        
        content.add_widget(close_btn)
        
        popup = Popup(
            title=TRANSLATIONS[self.current_language]['payment_completed'],
            title_size='20sp',
            title_align='center',
            content=content,
            size_hint=(None, None),
            size=(dp(400), dp(350)),  # Increased height to accommodate payment details
            separator_height=2
        )
        
        close_btn.bind(on_press=popup.dismiss)
        popup.open()
    
    def go_back(self):
        # Switch back to billing screen
        self.manager.current = 'billing'
    
    def show_error(self, message):
        # Show error popup with modern styling
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(10))
        
        # Add error icon
        error_icon = BoxLayout(
            size_hint=(None, None),
            size=(dp(40), dp(40)),
            pos_hint={'center_x': 0.5}
        )
        
        with error_icon.canvas.before:
            Color(0.9, 0.2, 0.2, 1)  # Red color for error icon
            Ellipse(pos=error_icon.pos, size=error_icon.size)
        
        content.add_widget(error_icon)
        
        content.add_widget(Label(text=message, halign='center', valign='middle', 
                               color=(0, 0, 0, 1), bold=True, font_size='18sp'))
        
        close_btn = Button(text='OK (Esc)', size_hint_y=None, height=dp(50), 
                          background_color=(0.7, 0.2, 0.2, 1),  # Red background
                          color=(1, 1, 1, 1),  # White text
                          bold=True, font_size='18sp')
        content.add_widget(close_btn)
        
        popup = Popup(
            title=TRANSLATIONS[self.current_language]['error'],
            title_size='20sp',
            title_align='center',
            content=content,
            size_hint=(None, None),
            size=(dp(350), dp(200)),
            separator_height=2
        )
        
        close_btn.bind(on_press=popup.dismiss)
        popup.open()
    
    def show_info(self, message):
        # Show info popup with modern styling
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(10))
        
        # Add success icon
        success_icon = BoxLayout(
            size_hint=(None, None),
            size=(dp(40), dp(40)),
            pos_hint={'center_x': 0.5}
        )
        
        with success_icon.canvas.before:
            Color(0.2, 0.7, 0.2, 1)  # Green color for success icon
            Ellipse(pos=success_icon.pos, size=success_icon.size)
        
        content.add_widget(success_icon)
        
        content.add_widget(Label(text=message, halign='center', valign='middle', 
                               color=(0, 0, 0, 1), bold=True, font_size='18sp'))
        
        close_btn = Button(text='OK (Esc)', size_hint_y=None, height=dp(50), 
                          background_color=(0.2, 0.6, 0.9, 1),  # Blue background
                          color=(1, 1, 1, 1),  # White text
                          bold=True, font_size='18sp')
        content.add_widget(close_btn)
        
        popup = Popup(
            title=TRANSLATIONS[self.current_language]['success'],
            title_size='20sp',
            title_align='center',
            content=content,
            size_hint=(None, None),
            size=(dp(350), dp(200)),
            separator_height=2
        )
        
        close_btn.bind(on_press=popup.dismiss)
        popup.open()
    
    def update_language_ui(self):
        # Update UI elements with current language (safe lookups)
        if hasattr(self, 'ids'):
            en = TRANSLATIONS.get('en', {})
            tr = TRANSLATIONS.get(self.current_language, en)

            # Update labels and buttons (guard each id in case KV doesn't define it)
            if hasattr(self.ids, 'account_manager_title'):
                self.ids.account_manager_title.text = tr.get('account_manager_title', en.get('account_manager_title', 'Account Manager'))
            if hasattr(self.ids, 'add_new_account_label'):
                self.ids.add_new_account_label.text = tr.get('add_new_account', en.get('add_new_account', 'Account'))
            if hasattr(self.ids, 'account_type_label'):
                self.ids.account_type_label.text = tr.get('account_type', en.get('account_type', 'Account Type'))
            if hasattr(self.ids, 'customer_name_label'):
                self.ids.customer_name_label.text = tr.get('customer_name', en.get('customer_name', 'Customer Name'))
            if hasattr(self.ids, 'phone_number_label'):
                self.ids.phone_number_label.text = tr.get('phone_number', en.get('phone_number', 'Phone Number'))
            if hasattr(self.ids, 'initial_balance_label'):
                self.ids.initial_balance_label.text = tr.get('initial_balance', en.get('initial_balance', 'Initial Balance'))
            if hasattr(self.ids, 'save_account_btn'):
                self.ids.save_account_btn.text = tr.get('save_account', en.get('save_account', 'Save Account'))
            if hasattr(self.ids, 'back_to_billing_btn'):
                self.ids.back_to_billing_btn.text = tr.get('back_to_billing', en.get('back_to_billing', 'Back to Billing'))

            # Update spinner values with safe defaults
            if hasattr(self.ids, 'account_type_spinner'):
                self.ids.account_type_spinner.values = [tr.get('customer_type', en.get('customer_type', 'Customer')), tr.get('supplier_type', en.get('supplier_type', 'Supplier'))]

            # Update spinner text if it's one of the values (guard hi missing)
            hi = TRANSLATIONS.get('hi', {})
            if hasattr(self.ids, 'account_type_spinner'):
                if self.ids.account_type_spinner.text in [en.get('customer_type', 'Customer'), hi.get('customer_type', 'Customer')]:
                    self.ids.account_type_spinner.text = tr.get('customer_type', en.get('customer_type', 'Customer'))
                elif self.ids.account_type_spinner.text in [en.get('supplier_type', 'Supplier'), hi.get('supplier_type', 'Supplier')]:
                    self.ids.account_type_spinner.text = tr.get('supplier_type', en.get('supplier_type', 'Supplier'))

class TransactionsScreen(Screen):
    current_language = StringProperty('en')  # Default language
    search_query = StringProperty('')
    filter_status = StringProperty('All')
    sort_by = StringProperty('date')
    
    def __init__(self, **kwargs):
        super(TransactionsScreen, self).__init__(**kwargs)
        self._keyboard = None
        # debounce + state
        self._last_search = ''

    def _clean_text(self, s):
        """Fix common mojibake encoding artifacts (e.g., Â, â sequences) produced
        when UTF-8 bytes were decoded incorrectly. If no fix is needed, return s.
        """
        try:
            if not s or not isinstance(s, str):
                return s
            # Quick heuristic: if we see the Latin-1 replacement characters like Â
            if 'Â' in s or '\u00e2' in s or '\u00c2' in s:
                try:
                    return s.encode('latin1').decode('utf-8')
                except Exception:
                    return s
            return s
        except Exception:
            return s
    
    def on_enter(self):
        # Bind keyboard events when the screen becomes active
        if self._keyboard:
            self._keyboard.unbind(on_key_down=self._on_key_down)
        self._keyboard = Window.request_keyboard(self._keyboard_closed, self, 'text')
        if self._keyboard:
            self._keyboard.bind(on_key_down=self._on_key_down)
        self.load_transactions()
        # Update UI with current language
        self.update_language_ui()
    
    def on_leave(self):
        # Unbind keyboard events when the screen is no longer active
        if hasattr(self, '_keyboard') and self._keyboard:
            self._keyboard.unbind(on_key_down=self._on_key_down)
            self._keyboard = None
    
    def _keyboard_closed(self):
        self._keyboard = None
    
    def _on_key_down(self, keyboard, keycode, text, modifiers):
        # Handle keyboard shortcuts
        if keycode[1] == 'escape':  # Esc - Go back
            self.go_back()
            return True
        elif keycode[1] == 'up':  # Up arrow - Scroll up
            self.scroll_up()
            return True
        elif keycode[1] == 'down':  # Down arrow - Scroll down
            self.scroll_down()
            return True
        return False
    
    def scroll_up(self):
        # Scroll up in the transactions list
        if hasattr(self, 'ids') and hasattr(self.ids, 'transactions_scroll'):
            scroll_view = self.ids.transactions_scroll
            if scroll_view.scroll_y < 1.0:
                # Scroll up by a small increment
                scroll_view.scroll_y = min(1.0, scroll_view.scroll_y + 0.1)
    
    def scroll_down(self):
        # Scroll down in the transactions list
        if hasattr(self, 'ids') and hasattr(self.ids, 'transactions_scroll'):
            scroll_view = self.ids.transactions_scroll
            if scroll_view.scroll_y > 0.0:
                # Scroll down by a small increment
                scroll_view.scroll_y = max(0.0, scroll_view.scroll_y - 0.1)

    # Search/filter/sort handlers
    def on_search_text(self, text):
        try:
            self.search_query = text.strip()
            # reload list
            self.load_transactions()
        except Exception:
            logger.exception('search handler failed')

    def on_filter_change(self, text):
        try:
            self.filter_status = text
            self.load_transactions()
        except Exception:
            logger.exception('filter handler failed')

    def on_sort_change(self, text):
        try:
            self.sort_by = text
            self.load_transactions()
        except Exception:
            logger.exception('sort handler failed')

    # Use popups for filter/sort to avoid spinner dropdown clipping on some platforms
    def show_filter_popup(self):
        try:
            options = ['All', 'Pending', 'Completed', 'Cancelled']
            content = BoxLayout(orientation='vertical', spacing=dp(6), padding=dp(6))
            popup = Popup(title='Filter', content=content, size_hint=(None, None), size=(dp(260), dp(240)))

            def do_choose(opt):
                self.on_filter_change(opt)
                popup.dismiss()

            for opt in options:
                btn = Button(text=opt, size_hint_y=None, height=dp(40), background_normal='', background_color=(0.95,0.95,0.95,1), color=(0,0,0,1))
                btn.bind(on_release=lambda inst, o=opt: do_choose(o))
                content.add_widget(btn)

            popup.open()
        except Exception:
            logger.exception('show_filter_popup failed')

    def show_sort_popup(self):
        try:
            options = ['date', 'amount', 'status']
            content = BoxLayout(orientation='vertical', spacing=dp(6), padding=dp(6))
            popup = Popup(title='Sort by', content=content, size_hint=(None, None), size=(dp(240), dp(200)))

            def do_choose(opt):
                self.on_sort_change(opt)
                popup.dismiss()

            for opt in options:
                btn = Button(text=opt, size_hint_y=None, height=dp(40), background_normal='', background_color=(0.95,0.95,0.95,1), color=(0,0,0,1))
                btn.bind(on_release=lambda inst, o=opt: do_choose(o))
                content.add_widget(btn)

            popup.open()
        except Exception:
            logger.exception('show_sort_popup failed')

    def open_filter_popup(self):
        # Popup to choose filter status (avoids spinner dropdown clipping)
        options = ['All', 'Pending', 'Completed', 'Cancelled']
        content = BoxLayout(orientation='vertical', spacing=dp(6), padding=dp(8))
        for opt in options:
            btn = Button(text=opt, size_hint_y=None, height=dp(42), background_normal='', background_color=(0.95,0.95,0.95,1), color=(0,0,0,1))
            def _set(opt_val, inst):
                try:
                    self.filter_status = opt_val
                    self.load_transactions()
                except Exception:
                    logger.exception('failed to set filter')
                finally:
                    popup.dismiss()
            btn.bind(on_release=partial(_set, opt))
            content.add_widget(btn)
        popup = Popup(title='Filter', content=content, size_hint=(None,None), size=(dp(240), dp(220)))
        popup.open()

    def open_sort_popup(self):
        # Popup to choose sort option
        options = ['date', 'amount', 'status']
        content = BoxLayout(orientation='vertical', spacing=dp(6), padding=dp(8))
        for opt in options:
            btn = Button(text=opt.title(), size_hint_y=None, height=dp(42), background_normal='', background_color=(0.95,0.95,0.95,1), color=(0,0,0,1))
            def _set(opt_val, inst):
                try:
                    self.sort_by = opt_val
                    self.load_transactions()
                except Exception:
                    logger.exception('failed to set sort')
                finally:
                    popup.dismiss()
            btn.bind(on_release=partial(_set, opt))
            content.add_widget(btn)
        popup = Popup(title='Sort by', content=content, size_hint=(None,None), size=(dp(240), dp(180)))
        popup.open()

    def _find_or_create_account_for_transaction(self, transaction):
        try:
            name = (transaction.get('party_name') or 'Customer').strip()
            phone = (transaction.get('phone') or '').strip()
            account = None
            if phone:
                account = get_account_by_phone(phone)
            accounts = []
            accounts_file = 'accounts.json'
            if os.path.exists(accounts_file):
                try:
                    with open(accounts_file, 'r', encoding='utf-8') as f:
                        accounts = json.load(f)
                except Exception:
                    accounts = []
            if not account and name:
                name_norm = normalize_name(name)
                for acc in accounts:
                    try:
                        if name_norm and normalize_name(acc.get('name','')) == name_norm:
                            account = acc
                            break
                    except Exception:
                        continue
            if account:
                return account
            total_bill, total_paid = compute_account_totals(name, phone)
            balance = max(0.0, (total_bill or 0) - (total_paid or 0))
            new_account = {
                'name': name or f'Customer-{datetime.now().strftime("%Y%m%d%H%M%S")}',
                'phone': phone,
                'type': 'Customer',
                'balance': balance,
                'total_bill': float(total_bill or 0),
                'total_paid': float(total_paid or 0),
                'color': (random.random(), random.random(), random.random(), 1)
            }
            accounts.append(new_account)
            try:
                with open('accounts.json', 'w', encoding='utf-8') as f:
                    json.dump(accounts, f, indent=4, ensure_ascii=False)
            except Exception:
                logger.exception('Failed saving new account for transaction payment')
            return new_account
        except Exception:
            logger.exception('_find_or_create_account_for_transaction failed')
            return None

    def _transaction_has_account(self, transaction):
        app = App.get_running_app()
        if not app or not hasattr(app, 'sm'):
            return False
        try:
            billing_screen = app.sm.get_screen('billing')
        except Exception:
            return False
        return billing_screen.check_customer_account_exists(
            transaction.get('party_name',''), transaction.get('phone','')
        )

    def pay_transaction(self, transaction, *args):
        try:
            if not transaction:
                return
            bill_type = str(transaction.get('bill_type','')).strip().lower()
            if bill_type in ('payment', 'payments'):
                self.show_info('This entry is already a payment.')
                return
            total, paid, remaining, _ = self._compute_transaction_totals(transaction)
            app = App.get_running_app()
            billing_screen = None
            has_account = False
            if app and hasattr(app, 'sm'):
                try:
                    billing_screen = app.sm.get_screen('billing')
                except Exception:
                    billing_screen = None
            if billing_screen:
                has_account = billing_screen.check_customer_account_exists(
                    transaction.get('party_name',''), transaction.get('phone','')
                )
            if not has_account:
                if remaining <= 0:
                    self.show_info('This bill is already marked as paid in the history.')
                    return
                self._prompt_transaction_payment(transaction, remaining)
                return
            account = self._find_or_create_account_for_transaction(transaction)
            if not account:
                self.show_error('Unable to prepare customer account for payment.')
                return
            accounts_screen = self.manager.get_screen('account_details')
            accounts_screen.load_account_details(account)
            self.manager.current = 'account_details'
            Clock.schedule_once(lambda dt: accounts_screen.open_pay_now_modal(), 0.2)
        except Exception:
            logger.exception('pay_transaction failed')
            self.show_error('Failed to open payment dialog.')
    
    def export_to_excel(self):
        # Export currently filtered transactions to Excel (writes filtered view)
        try:
            transactions_file = 'transactions.json'
            transactions = []
            if os.path.exists(transactions_file):
                with open(transactions_file, 'r') as f:
                    transactions = json.load(f)
        except Exception:
            transactions = []

        # Apply same filtering as load_transactions
        # Use normalized query (collapses whitespace and lowercases) for robust matching
        q = normalize_name(self.search_query)
        fstatus = (self.filter_status or 'All')
        filtered = []
        for t in transactions:
            ok = True
            if fstatus and fstatus != 'All':
                if t.get('status','').lower() != fstatus.lower():
                    ok = False
            if ok and q:
                hay = normalize_name(' '.join([str(t.get('bill_no','')), str(t.get('party_name','')), str(t.get('date','')), str(t.get('net_total',''))]))
                if q and q not in hay:
                    ok = False
            if ok:
                filtered.append(t)

        # Write to Excel using openpyxl
        try:
            from openpyxl import Workbook
            wb = Workbook()
            ws = wb.active
            ws.title = 'Transactions'
            headers = ['BillNo','Date','Type','Customer','Phone','Amount','Status']
            ws.append(headers)
            for t in filtered:
                ws.append([
                    t.get('bill_no',''),
                    t.get('date',''),
                    t.get('bill_type',''),
                    t.get('party_name',''),
                    t.get('phone',''),
                    t.get('net_total',0),
                    t.get('status','')
                ])
            excel_path = os.path.abspath(f"transactions_export_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
            wb.save(excel_path)
            # Try to open the exported file automatically on Windows for convenience
            try:
                # Try to open the exported file automatically (uses safe helper)
                safe_open_or_print(excel_path, do_print=False, owner=self)
            except Exception:
                logger.exception('Could not open exported excel file automatically')
            self.show_info(f"{TRANSLATIONS[self.current_language]['transactions_exported']} {excel_path}")
        except Exception as e:
            logger.exception('Export to Excel failed')
            self.show_error(f"Failed to export transactions: {e}")

    
    def load_transactions(self):
        # Clear the current transaction list
        if not hasattr(self, 'ids') or not hasattr(self.ids, 'transactions_list'):
            return

        self.ids.transactions_list.clear_widgets()

        transactions_file = 'transactions.json'
        transactions = []

        # Load transactions from file if it exists
        if os.path.exists(transactions_file):
            try:
                with open(transactions_file, 'r') as f:
                    transactions = json.load(f)
            except Exception:
                transactions = []

        # Header row (table-like) matching the requested columns from screenshot
        card = BoxLayout(orientation='vertical', size_hint_y=None, height=dp(40), padding=dp(6))
        with card.canvas.before:
            Color(1, 1, 1, 1)
            rect_card = Rectangle(pos=(card.x, card.y), size=(card.width, card.height))
        card.bind(pos=lambda inst, val: setattr(rect_card, 'pos', val), size=lambda inst, val: setattr(rect_card, 'size', val))

        header = BoxLayout(size_hint_y=None, height=dp(36), spacing=dp(6), padding=dp(6))
        # Columns: Tran Date, Due Date, Amount, Description, Check, Who, Balance, Receipt, Balance Paid, Interest, Fees, Note Paid
        cols = [
            ('Tran Date', 0.10),
            ('Due Date', 0.10),
            ('Amount', 0.10),
            ('Description', 0.16),
            ('Check', 0.06),
            ('Who', 0.08),
            ('Balance', 0.10),
            ('Receipt', 0.08),
            ('Balance Paid', 0.06),
            ('Interest', 0.06),
            ('Fees', 0.05),
            ('Note Paid', 0.05),
            ('Pay', 0.06)
        ]
        for text, w in cols:
            lbl = Label(text=text, size_hint_x=w, halign='center', valign='middle', color=(0.12,0.12,0.12,1), bold=True)
            lbl.bind(size=lambda inst, val: setattr(inst, 'text_size', (inst.width, None)))
            header.add_widget(lbl)
        card.add_widget(header)
        self.ids.transactions_list.add_widget(card)

        # Rows (read-only, table-style with zebra striping)
        for i, tx in enumerate(transactions):
            container = BoxLayout(orientation='horizontal', size_hint_y=None, height=dp(56), spacing=dp(6), padding=dp(6))

            # Zebra stripe background for readability
            bg_light = (1, 1, 1, 1)
            bg_dark = (0.985, 0.985, 0.985, 1)
            with container.canvas.before:
                Color(*(bg_light if i % 2 == 0 else bg_dark))
                rect = Rectangle(pos=container.pos, size=container.size)
            container.bind(pos=lambda inst, val, r=rect: setattr(r, 'pos', val), size=lambda inst, val, r=rect: setattr(r, 'size', val))

            # Tran Date
            date_text = str(tx.get('date','')).split()[0]
            date_lbl = Label(text=date_text, size_hint_x=0.10, halign='left', valign='middle', color=(0,0,0,1))
            date_lbl.bind(size=lambda inst, val: setattr(inst, 'text_size', (inst.width, None)))
            container.add_widget(date_lbl)

            # Due Date (if present)
            due_text = tx.get('due_date', '') or tx.get('due', '') or ''
            due_lbl = Label(text=str(due_text), size_hint_x=0.10, halign='left', valign='middle', color=(0,0,0,1))
            due_lbl.bind(size=lambda inst, val: setattr(inst, 'text_size', (inst.width, None)))
            container.add_widget(due_lbl)

            # Amount
            total, paid, remaining, bill_type = self._compute_transaction_totals(tx)
            amount_lbl = Label(text=f"₹ {total:.2f}", size_hint_x=0.10, halign='right', valign='middle', color=(0,0,0,1))
            amount_lbl.bind(size=lambda inst, val: setattr(inst, 'text_size', (inst.width, None)))
            container.add_widget(amount_lbl)

            # Description
            desc = tx.get('description') or tx.get('category') or tx.get('bill_type') or '-'
            desc_lbl = Label(text=str(desc), size_hint_x=0.16, halign='left', valign='middle', color=(0,0,0,1))
            desc_lbl.bind(size=lambda inst, val: setattr(inst, 'text_size', (inst.width, None)))
            container.add_widget(desc_lbl)

            # Check / Who / Balance / Receipt / Balance Paid / Interest / Fees / Note Paid columns
            try:
                if not tx.get('party_name') and tx.get('phone'):
                    acct = get_account_by_phone(tx.get('phone'))
                    if acct and acct.get('name'):
                        tx['party_name'] = acct.get('name')
            except Exception:
                pass
            # Check number / Check column
            check_val = tx.get('check_no') or tx.get('check', '')
            check_lbl = Label(text=str(check_val), size_hint_x=0.06, halign='center', valign='middle', color=(0,0,0,1))
            check_lbl.bind(size=lambda inst, val: setattr(inst, 'text_size', (inst.width, None)))
            container.add_widget(check_lbl)

            # Who
            who_val = tx.get('who') or tx.get('entered_by') or tx.get('account_manager') or tx.get('party_name') or '-'
            who_lbl = Label(text=str(who_val), size_hint_x=0.08, halign='left', valign='middle', color=(0,0,0,1))
            who_lbl.bind(size=lambda inst, val: setattr(inst, 'text_size', (inst.width, None)))
            container.add_widget(who_lbl)

            total, paid, remaining, bill_type = self._compute_transaction_totals(tx)

            balance_text = f"₹ {remaining:.2f}"
            balance_color = (0.6,0,0,1) if remaining > 0 else (0.2,0.6,0.2,1)
            if remaining <= 0:
                balance_text += ' (Paid)'
            balance_lbl = Label(text=balance_text, size_hint_x=0.10, halign='right', valign='middle', color=balance_color)
            balance_lbl.bind(size=lambda inst, val: setattr(inst, 'text_size', (inst.width, None)))
            container.add_widget(balance_lbl)

            # Receipt number (if any). For payments prefer payment_details.reference
            receipt_val = tx.get('payment_details', {}).get('reference') or tx.get('receipt_no') or tx.get('receipt', '')
            receipt_lbl = Label(text=str(receipt_val), size_hint_x=0.08, halign='center', valign='middle', color=(0,0,0,1))
            receipt_lbl.bind(size=lambda inst, val: setattr(inst, 'text_size', (inst.width, None)))
            container.add_widget(receipt_lbl)

            # Balance Paid (show paid amount)
            balance_paid_lbl = Label(text=f"₹ {paid:.2f}", size_hint_x=0.06, halign='right', valign='middle', color=(0,0,0,1))
            balance_paid_lbl.bind(size=lambda inst, val: setattr(inst, 'text_size', (inst.width, None)))
            container.add_widget(balance_paid_lbl)

            # Interest
            interest_val = tx.get('interest', '')
            interest_lbl = Label(text=str(interest_val), size_hint_x=0.06, halign='right', valign='middle', color=(0,0,0,1))
            interest_lbl.bind(size=lambda inst, val: setattr(inst, 'text_size', (inst.width, None)))
            container.add_widget(interest_lbl)

            # Fees
            fees_val = tx.get('fees', '')
            fees_lbl = Label(text=str(fees_val), size_hint_x=0.05, halign='right', valign='middle', color=(0,0,0,1))
            fees_lbl.bind(size=lambda inst, val: setattr(inst, 'text_size', (inst.width, None)))
            container.add_widget(fees_lbl)

            # Note Paid
            note_paid_val = tx.get('note_paid', '')
            note_lbl = Label(text=str(note_paid_val), size_hint_x=0.05, halign='left', valign='middle', color=(0,0,0,1))
            note_lbl.bind(size=lambda inst, val: setattr(inst, 'text_size', (inst.width, None)))
            container.add_widget(note_lbl)

            # Pay button for outstanding bills (falls back to blank spacer when not applicable)
            has_account = self._transaction_has_account(tx)
            if remaining > 0 and bill_type not in ('payment', 'payments') and not has_account:
                pay_btn = Button(
                    text='Pay',
                    size_hint_x=0.06,
                    background_color=(0.2, 0.6, 0.9, 1),
                    color=(1, 1, 1, 1)
                )
                pay_btn.bind(on_release=partial(self.pay_transaction, tx))
                container.add_widget(pay_btn)
            else:
                spacer = Label(size_hint_x=0.06)
                container.add_widget(spacer)

            # No row-level actions in read-only mode — provide a lightweight View on touch (row clickable)
            # we keep the container clickable via _maybe_show_details_touch if desired
            container.bind(on_touch_down=lambda w, touch, tx=tx: self._maybe_show_details_touch(tx, w, touch))
            # Do not add Edit/Delete/Pay buttons — transactions are read-only here

            self.ids.transactions_list.add_widget(container)

        # Footer: transactions are read-only — show a small info bar instead of a New button
        footer = BoxLayout(size_hint_y=None, height=dp(56), padding=dp(8))
        footer_card = BoxLayout(orientation='horizontal', padding=dp(12), spacing=dp(12))
        with footer_card.canvas.before:
            Color(0.98,0.98,0.98,1)
            rectf = Rectangle(pos=footer_card.pos, size=footer_card.size)
        footer_card.bind(pos=lambda inst, val: setattr(rectf, 'pos', val), size=lambda inst, val: setattr(rectf, 'size', val))
        info_lbl = Label(text='Transaction history is read-only. Use Customer Account → Pay Now to record payments.', halign='left', valign='middle', color=(0.2,0.2,0.2,1))
        info_lbl.bind(size=lambda inst, val: setattr(inst, 'text_size', (inst.width, None)))
        footer_card.add_widget(info_lbl)
        footer.add_widget(footer_card)
        self.ids.transactions_list.add_widget(footer)
    
    def show_transaction_details(self, transaction, *args):
        # Create a popup to show transaction details
        content = BoxLayout(orientation='vertical', spacing=dp(15), padding=dp(15))
        
        # Add transaction details
        details_layout = GridLayout(cols=2, spacing=dp(10), size_hint_y=None, height=dp(200))
        details_layout.add_widget(Label(text=TRANSLATIONS[self.current_language]['bill_no'], bold=True, color=(0, 0, 0, 1)))
        details_layout.add_widget(Label(text=transaction['bill_no'], color=(0, 0, 0, 1)))
        details_layout.add_widget(Label(text=TRANSLATIONS[self.current_language]['date'], bold=True, color=(0, 0, 0, 1)))
        details_layout.add_widget(Label(text=transaction['date'].split()[0], color=(0, 0, 0, 1)))
        details_layout.add_widget(Label(text=TRANSLATIONS[self.current_language]['customer'], bold=True, color=(0, 0, 0, 1)))
        details_layout.add_widget(Label(text=transaction.get('party_name', ''), color=(0, 0, 0, 1)))
        details_layout.add_widget(Label(text=TRANSLATIONS[self.current_language]['amount'], bold=True, color=(0, 0, 0, 1)))
        details_layout.add_widget(Label(text=f"Rs. {transaction['net_total']:.2f}", color=(0, 0, 0, 1)))
        details_layout.add_widget(Label(text=TRANSLATIONS[self.current_language]['status'], bold=True, color=(0, 0, 0, 1)))
        details_layout.add_widget(Label(text=transaction.get('status', 'Completed'), color=(0.2, 0.7, 0.2, 1)))
        
        content.add_widget(details_layout)
        
        # Add close button
        close_btn = Button(
            text=TRANSLATIONS[self.current_language]['close'],
            size_hint_y=None,
            height=dp(40),
            background_color=(0.2, 0.6, 0.9, 1),
            color=(1, 1, 1, 1)
        )
        content.add_widget(close_btn)
        
        # Create the popup
        popup = Popup(
            title=TRANSLATIONS[self.current_language]['transaction_details'],
            title_size='20sp',
            content=content,
            size_hint=(None, None),
            size=(dp(400), dp(300)),
            separator_height=2
        )
        
        close_btn.bind(on_press=popup.dismiss)
        popup.open()

    def _maybe_show_details_touch(self, transaction, widget, touch):
        # Helper for row touch - show details when row is clicked (not dragged)
        try:
            if widget.collide_point(*touch.pos):
                self.show_transaction_details(transaction)
                return True
        except Exception:
            pass
        return False

    def _compute_transaction_totals(self, tx):
        total = 0.0
        for field in ('net_total', 'total', 'amount', 'grand_total', 'bill_amount'):
            candidate = tx.get(field)
            if candidate is None:
                continue
            try:
                total = float(candidate)
                break
            except Exception:
                continue
        bill_type = str(tx.get('bill_type', '')).strip().lower()
        paid = 0.0
        remaining = 0.0
        try:
            if bill_type in ('payment', 'payments'):
                paid = float(tx.get('payment_details', {}).get('amount', total))
                if 'remaining_balance' in tx and tx.get('remaining_balance') is not None:
                    remaining = float(tx.get('remaining_balance') or 0)
                else:
                    try:
                        tb, tp = compute_account_totals(tx.get('party_name', ''), tx.get('phone', ''))
                        remaining = max(0.0, float(tb or 0) - float(tp or 0))
                    except Exception:
                        remaining = 0.0
            else:
                paid = float(tx.get('paid', tx.get('total_paid', 0) or 0))
                try:
                    if os.path.exists('payments.json'):
                        with open('payments.json', 'r', encoding='utf-8') as pfh:
                            pf = json.load(pfh)
                    else:
                        pf = []
                    for p in pf:
                        if p.get('bill_no') and p.get('bill_no') == tx.get('bill_no'):
                            paid += float(p.get('amount', 0) or 0)
                except Exception:
                    pass
                remaining = max(0.0, total - paid)
        except Exception:
            paid = float(tx.get('payment_details', {}).get('amount', tx.get('paid', tx.get('total_paid', 0) or 0) or 0))
            remaining = max(0.0, total - paid)
        return total, paid, remaining, bill_type

    def _load_all_transactions(self):
        transactions = []
        if os.path.exists('transactions.json'):
            try:
                with open('transactions.json', 'r', encoding='utf-8') as f:
                    transactions = json.load(f)
            except Exception:
                transactions = []
        return transactions

    def _save_transactions(self, transactions):
        try:
            with open('transactions.json', 'w', encoding='utf-8') as f:
                json.dump(transactions, f, indent=4)
            return True
        except Exception:
            logger.exception('Failed saving transactions')
            return False

    def _record_payment_history_payment(self, transaction, amount, pay_date, pay_mode):
        transactions = self._load_all_transactions()
        total, prev_paid, _, _ = self._compute_transaction_totals(transaction)
        original_updated = False
        for t in transactions:
            if t.get('bill_no') == transaction.get('bill_no'):
                paid_before = float(t.get('paid', t.get('total_paid', 0) or 0) or 0)
                paid_after = paid_before + amount
                t['paid'] = paid_after
                remaining = max(0.0, total - paid_after)
                t['remaining'] = remaining
                t['status'] = 'Paid' if remaining <= 0 else 'Pending'
                original_updated = True
                break
        if not original_updated:
            transactions.append(transaction)
        payment_no = f"PAY-{datetime.now().strftime('%Y%m%d')}-{''.join(random.choices(string.digits, k=4))}"
        payment_transaction = {
            'bill_no': payment_no,
            'date': f"{pay_date} 00:00:00",
            'bill_type': 'Payment',
            'category': 'Payment',
            'party_name': transaction.get('party_name'),
            'phone': transaction.get('phone', ''),
            'items': [{'name': 'Payment', 'rate': amount, 'quantity': 1, 'commission': 0, 'amount': amount, 'commission_amount': 0}],
            'total': amount,
            'total_commission': 0,
            'net_total': amount,
            'status': 'Completed',
            'related_bill_no': transaction.get('bill_no'),
            'payment_details': {
                'amount': amount,
                'date': pay_date,
                'payment_method': pay_mode,
                'reference': payment_no,
                'remaining_balance': max(0.0, total - (prev_paid + amount))
            }
        }
        transactions.append(payment_transaction)
        self._save_transactions(transactions)

    def _prompt_transaction_payment(self, transaction, remaining_amount):
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(10))
        amount_input = TextInput(text=f"{remaining_amount:.2f}" if remaining_amount else '', multiline=False, input_filter='float', size_hint_y=None, height=dp(40))
        content.add_widget(Label(text=f"Paying bill {transaction.get('bill_no', '')}", bold=True, font_size='16sp'))
        content.add_widget(amount_input)
        btns = BoxLayout(size_hint_y=None, height=dp(50), spacing=dp(8))
        cancel = Button(text='Cancel', background_color=(0.7, 0.2, 0.2, 1))
        confirm = Button(text='Record Payment', background_color=(0.2, 0.7, 0.2, 1))
        btns.add_widget(cancel)
        btns.add_widget(confirm)
        content.add_widget(btns)
        popup = Popup(title='Record Payment', content=content, size_hint=(None, None), size=(dp(360), dp(220)))

        def do_cancel(instance):
            popup.dismiss()

        def do_confirm(instance):
            amt_text = (amount_input.text or '').strip()
            if not amt_text:
                self.show_error('Please enter payment amount')
                return
            try:
                amt = float(amt_text)
                if amt <= 0:
                    self.show_error('Payment must be greater than 0')
                    return
            except Exception:
                self.show_error('Invalid payment amount')
                return
            pay_date = datetime.now().strftime('%Y-%m-%d')
            self._record_payment_history_payment(transaction, amt, pay_date, 'Cash')
            self.load_transactions()
            popup.dismiss()
            self.show_info('Payment recorded in transaction history')

        cancel.bind(on_release=do_cancel)
        confirm.bind(on_release=do_confirm)
        popup.open()

    def _maybe_mark_as_paid_touch(self, transaction, widget, touch):
        try:
            if widget.collide_point(*touch.pos):
                self.mark_as_paid(transaction)
                return True
        except Exception:
            pass
        return False

    def open_edit_transaction(self, transaction, *args):
        # Editing transactions is disabled — transactions are read-only. Show informational popup.
        try:
            self.show_info('Transaction editing is disabled. Use Customer Account → Pay Now to record payments.')
        except Exception:
            logger.exception('open_edit_transaction called but failed to show info')

    def delete_transaction(self, transaction, *args):
        # Deleting transactions is disabled — transactions are read-only.
        try:
            self.show_info('Transaction deletion is disabled. Use Customer Account → Pay Now to record payments.')
        except Exception:
            logger.exception('delete_transaction called but failed to show info')

    def open_add_transaction_popup(self):
        # Direct manual addition of transactions is disabled to centralize payments in Account Details.
        try:
            self.show_info('Manual transaction addition is disabled. Use Customer Account → Pay Now to record payments.')
        except Exception:
            logger.exception('open_add_transaction_popup called but failed to show info')
    
    def mark_as_paid(self, transaction, *args):
        # Create a popup to ask for payment amount
        content = BoxLayout(orientation='vertical', spacing=dp(15), padding=dp(15))
        
        # Add payment amount input
        payment_layout = BoxLayout(orientation='vertical', spacing=dp(10))
        payment_layout.add_widget(Label(
            text=f"{TRANSLATIONS[self.current_language]['processing_payment_for']} {transaction['party_name']}",
            bold=True,
            font_size='18sp',
            color=(0, 0, 0, 1)
        ))
        payment_layout.add_widget(Label(
            text=f"{TRANSLATIONS[self.current_language]['bill_amount']}: Rs. {transaction['net_total']:.2f}",
            font_size='16sp',
            color=(0, 0, 0, 1)
        ))
        
        amount_input = TextInput(
            hint_text=TRANSLATIONS[self.current_language]['enter_payment_amount'],
            multiline=False,
            input_filter='float',
            size_hint_y=None,
            height=dp(40),
            font_size='16sp'
        )
        payment_layout.add_widget(amount_input)
        content.add_widget(payment_layout)
        
        # Add buttons
        button_layout = BoxLayout(orientation='horizontal', spacing=dp(10), size_hint_y=None, height=dp(50))
        
        cancel_btn = Button(
            text=TRANSLATIONS[self.current_language]['cancel'],
            background_color=(0.7, 0.2, 0.2, 1),
            color=(1, 1, 1, 1),
            bold=True
        )
        button_layout.add_widget(cancel_btn)
        
        process_btn = Button(
            text=TRANSLATIONS[self.current_language]['process_payment'],
            background_color=(0.2, 0.7, 0.2, 1),
            color=(1, 1, 1, 1),
            bold=True
        )
        button_layout.add_widget(process_btn)
        content.add_widget(button_layout)
        
        # Create the popup
        popup = Popup(
            title=TRANSLATIONS[self.current_language]['process_payment'],
            title_size='20sp',
            content=content,
            size_hint=(None, None),
            size=(dp(400), dp(250)),
            separator_height=2
        )
        
        # Define button actions
        def cancel_payment(instance):
            popup.dismiss()
        
        def process_payment(instance):
            payment_amount = amount_input.text
            
            if not payment_amount:
                self.show_error(TRANSLATIONS[self.current_language]['please_enter_payment_amount'])
                return
            
            try:
                payment_value = float(payment_amount)
                if payment_value <= 0:
                    self.show_error(TRANSLATIONS[self.current_language]['payment_amount_must_be_greater_than_0'])
                    return
                
                # Close the popup
                popup.dismiss()
                
                # Process the payment
                self.complete_payment(transaction, payment_value)
                
            except ValueError:
                self.show_error(TRANSLATIONS[self.current_language]['invalid_payment_amount'])
        
        cancel_btn.bind(on_press=cancel_payment)
        process_btn.bind(on_press=process_payment)
        
        popup.open()
    
    def complete_payment(self, transaction, payment_amount):
        # Delegate payment processing to core.process_payment_transaction (single source of truth)
        try:
            updated_tx, payment_record, updated_acc = core.process_payment_transaction(
                transaction.get('bill_no'), float(payment_amount)
            )
        except Exception as e:
            logger.exception('Payment processing failed in core')
            try:
                self.show_error(f"Payment processing failed: {e}")
            except Exception:
                pass
            return

        # Best-effort: schedule WhatsApp/SMS via BillingScreen helper
        try:
            if updated_tx and updated_tx.get('phone'):
                try:
                    app = App.get_running_app()
                    if app and hasattr(app, 'sm'):
                        billing_screen = app.sm.get_screen('billing')
                        if hasattr(billing_screen, 'schedule_send_sms'):
                            billing_screen.schedule_send_sms(updated_tx.get('phone'), updated_tx, delay=2)
                except Exception:
                    logger.exception('Failed to access billing screen for scheduling SMS')
        except Exception:
            logger.exception('Failed to schedule WhatsApp/SMS after payment')

        # Refresh UI data: reload transactions and accounts lists
        try:
            self.load_transactions()
        except Exception:
            logger.exception('Failed to reload transactions after payment')

        try:
            accounts_screen = self.manager.get_screen('accounts')
            if hasattr(accounts_screen, 'load_accounts'):
                accounts_screen.load_accounts()
        except Exception:
            logger.exception('Failed to refresh accounts screen after payment')

        # If AccountDetails is open for this customer, reload it from disk
        try:
            app = App.get_running_app()
            if app and hasattr(app, 'sm'):
                acc_details = app.sm.get_screen('account_details')
                # Try to match by phone first then name
                party = (updated_tx or {}).get('party_name') or transaction.get('party_name')
                phone = (updated_tx or {}).get('phone') or transaction.get('phone')
                accounts_file = 'accounts.json'
                if os.path.exists(accounts_file):
                    with open(accounts_file, 'r', encoding='utf-8') as f:
                        accounts = json.load(f)
                    matched = None
                    pnorm = normalize_phone(phone) if phone else ''
                    if pnorm:
                        for a in accounts:
                            if normalize_phone(a.get('phone', '')) == pnorm:
                                matched = a
                                break
                    if not matched and party:
                        for a in accounts:
                            try:
                                if normalize_name(a.get('name', '')) == normalize_name(party):
                                    matched = a
                                    break
                            except Exception:
                                # fallback to a safe lower-case compare if normalization unexpectedly fails
                                if str(a.get('name', '')).strip().lower() == str(party).strip().lower():
                                    matched = a
                                    break
                    if matched and hasattr(acc_details, 'load_account_details'):
                        acc_details.load_account_details(matched)
        except Exception:
            logger.exception('Failed refreshing account details after payment')

        # AI summary (guarded)
        try:
            customer_name = (updated_tx or {}).get('party_name') or transaction.get('party_name')
            total_bill = (updated_acc or {}).get('total_bill', 0)
            total_paid = (updated_acc or {}).get('total_paid', 0)
            if ai_assistant and hasattr(ai_assistant, 'generate_payment_summary'):
                ai_summary = ai_assistant.generate_payment_summary(
                    customer_name, float(payment_amount), total_bill, total_paid
                )
                try:
                    self.show_ai_summary_popup(ai_summary, payment_amount, (updated_tx or {}).get('bill_no'))
                except Exception:
                    pass
        except Exception:
            logger.exception('AI generate_payment_summary failed')

        # Inform the user
        try:
            self.show_info(TRANSLATIONS[self.current_language]['payment_added_successfully'])
        except Exception:
            pass
    
    def record_payment(self, customer_name, phone, amount):
        # Record the payment in the payments file
        payments_file = 'payments.json'
        payments = []
        
        # Load existing payments if file exists
        if os.path.exists(payments_file):
            try:
                with open(payments_file, 'r') as f:
                    payments = json.load(f)
            except:
                payments = []
        
        # Add new payment
        new_payment = {
            "customer_name": customer_name,
            "phone": phone,
            "amount": amount,
            "date": datetime.now().strftime("%Y-%m-%d")
        }
        payments.append(new_payment)
        
        # Save payments
        try:
            with open(payments_file, 'w') as f:
                json.dump(payments, f, indent=4)
            logger.info("Payment recorded successfully")
        except Exception as e:
            logger.error(f"Error recording payment: {e}")
            self.show_error(f"Error recording payment: {e}")
    
    def update_customer_paid_amount(self, customer_name, amount):
        # Prefer canonical updater in core (updates total_paid, balance and advance)
        try:
            updated = core.update_account_after_payment(customer_name, None, amount)
            if updated:
                return
        except Exception:
            logger.exception('core.update_account_after_payment failed in update_customer_paid_amount')

        # Fallback: update accounts.json directly (legacy behavior)
        accounts_file = 'accounts.json'
        accounts = []
        if os.path.exists(accounts_file):
            try:
                with open(accounts_file, 'r', encoding='utf-8') as f:
                    accounts = json.load(f)
            except Exception:
                accounts = []

        for account in accounts:
            try:
                if normalize_name(account.get('name', '')) == normalize_name(customer_name):
                    try:
                        # Prefer reusing the canonical updater to keep arithmetic consistent
                        self.update_account_balance(account.get('name',''), float(amount or 0), 'payment')
                    except Exception:
                        # Legacy fallback: increment total_paid and persist
                        try:
                            if 'total_paid' not in account:
                                account['total_paid'] = 0
                            account['total_paid'] += amount
                            with open(accounts_file, 'w', encoding='utf-8') as f:
                                json.dump(accounts, f, indent=4, ensure_ascii=False)
                            logger.info("Customer paid amount updated successfully (legacy fallback)")
                        except Exception as e:
                            logger.error(f"Error updating customer paid amount: {e}")
                    break
            except Exception:
                continue
    
    def show_ai_summary_popup(self, summary, payment_amount=None, bill_no=None):
        # Show AI summary popup with 3D effect and enhanced payment details
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(10))
        
        # Add AI icon
        ai_icon_layout = BoxLayout(
            size_hint_y=None,
            height=dp(50),
            spacing=dp(10)
        )
        
        # Create AI icon using canvas with 3D effect
        ai_icon = BoxLayout(
            size_hint=(None, None),
            size=(dp(40), dp(40)),
            pos_hint={'center_x': 0.5}
        )
        
        with ai_icon.canvas.before:
            Color(0.2, 0.6, 0.9, 1)  # Blue color for AI icon
            Ellipse(pos=ai_icon.pos, size=ai_icon.size)
            # Add 3D effect
            Color(0, 0, 0, 0.2)
            shadow = Ellipse(pos=(ai_icon.x+2, ai_icon.y-2), size=ai_icon.size)
        
        ai_icon_layout.add_widget(ai_icon)
        ai_icon_layout.add_widget(Label(
            text=TRANSLATIONS[self.current_language]['ai_generated_payment_summary'],
            bold=True,
            font_size='20sp',
            color=(0.2, 0.6, 0.9, 1)
        ))
        
        content.add_widget(ai_icon_layout)
        
        # Add payment details if available
        if payment_amount is not None and bill_no is not None:
            payment_details = BoxLayout(
                orientation='vertical',
                size_hint_y=None,
                height=dp(60),
                spacing=dp(5)
            )
            
            with payment_details.canvas.before:
                Color(0.95, 0.95, 0.95, 1)  # Light gray background
                rect = Rectangle(pos=payment_details.pos, size=payment_details.size)
            payment_details.bind(pos=lambda instance, value: setattr(rect, 'pos', value),
                              size=lambda instance, value: setattr(rect, 'size', value))
            
            payment_details.add_widget(Label(
                text=f"{TRANSLATIONS[self.current_language]['payment_amount']}: Rs. {payment_amount:.2f}",
                bold=True,
                color=(0, 0, 0, 1),
                font_size='16sp',
                halign='center'
            ))
            
            payment_details.add_widget(Label(
                text=f"{TRANSLATIONS[self.current_language]['bill_reference']}: {bill_no}",
                bold=True,
                color=(0, 0, 0, 1),
                font_size='16sp',
                halign='center'
            ))
            
            content.add_widget(payment_details)
        
        # Add summary text
        summary_label = Label(
            text=summary,
            halign='left',
            valign='top',
            text_size=(dp(350), None),
            size_hint_y=None,
            height=dp(150),
            color=(0, 0, 0, 1),  # Black text for better visibility
            bold=True,
            font_size='18sp'
        )
        content.add_widget(summary_label)
        
        # Add close button with 3D effect
        close_btn = Button(
            text='Close (Esc)',
            size_hint_y=None,
            height=dp(50),
            background_color=(0.2, 0.6, 0.9, 1),  # Blue background
            color=(1, 1, 1, 1),  # White text
            bold=True,
            font_size='18sp'
        )
        
        # Add 3D effect to button
        with close_btn.canvas.before:
            Color(0, 0, 0, 0.3)
            btn_shadow = Rectangle(pos=(close_btn.x+2, close_btn.y-2), 
                                 size=close_btn.size)
        close_btn.bind(pos=lambda instance, value: setattr(btn_shadow, 'pos', (instance.x+2, instance.y-2)),
                     size=lambda instance, value: setattr(btn_shadow, 'size', instance.size))
        
        content.add_widget(close_btn)
        
        popup = Popup(
            title=TRANSLATIONS[self.current_language]['payment_completed'],
            title_size='20sp',
            title_align='center',
            content=content,
            size_hint=(None, None),
            size=(dp(400), dp(350)),  # Increased height to accommodate payment details
            separator_height=2
        )
        
        close_btn.bind(on_press=popup.dismiss)
        popup.open()
    
    def go_back(self):
        # Switch back to billing screen
        self.manager.current = 'billing'
    
    def show_error(self, message):
        # Show error popup with modern styling
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(10))
        
        # Add error icon
        error_icon = BoxLayout(
            size_hint=(None, None),
            size=(dp(40), dp(40)),
            pos_hint={'center_x': 0.5}
        )
        
        with error_icon.canvas.before:
            Color(0.9, 0.2, 0.2, 1)  # Red color for error icon
            Ellipse(pos=error_icon.pos, size=error_icon.size)
        
        content.add_widget(error_icon)
        
        content.add_widget(Label(text=message, halign='center', valign='middle', 
                               color=(0, 0, 0, 1), bold=True, font_size='18sp'))
        
        close_btn = Button(text='OK (Esc)', size_hint_y=None, height=dp(50), 
                          background_color=(0.7, 0.2, 0.2, 1),  # Red background
                          color=(1, 1, 1, 1),  # White text
                          bold=True, font_size='18sp')
        content.add_widget(close_btn)
        
        popup = Popup(
            title=TRANSLATIONS[self.current_language]['error'],
            title_size='20sp',
            title_align='center',
            content=content,
            size_hint=(None, None),
            size=(dp(350), dp(200)),
            separator_height=2
        )
        
        close_btn.bind(on_press=popup.dismiss)
        popup.open()
    
    def show_info(self, message):
        # Show info popup with modern styling
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(10))
        
        # Add success icon
        success_icon = BoxLayout(
            size_hint=(None, None),
            size=(dp(40), dp(40)),
            pos_hint={'center_x': 0.5}
        )
        
        with success_icon.canvas.before:
            Color(0.2, 0.7, 0.2, 1)  # Green color for success icon
            Ellipse(pos=success_icon.pos, size=success_icon.size)
        
        content.add_widget(success_icon)
        
        content.add_widget(Label(text=message, halign='center', valign='middle', 
                               color=(0, 0, 0, 1), bold=True, font_size='18sp'))
        
        close_btn = Button(text='OK (Esc)', size_hint_y=None, height=dp(50), 
                          background_color=(0.2, 0.6, 0.9, 1),  # Blue background
                          color=(1, 1, 1, 1),  # White text
                          bold=True, font_size='18sp')
        content.add_widget(close_btn)
        
        popup = Popup(
            title=TRANSLATIONS[self.current_language]['success'],
            title_size='20sp',
            title_align='center',
            content=content,
            size_hint=(None, None),
            size=(dp(350), dp(200)),
            separator_height=2
        )
        
        close_btn.bind(on_press=popup.dismiss)
        popup.open()
    
    def update_language_ui(self):
        # Update UI elements with current language safely
        if hasattr(self, 'ids'):
            en = TRANSLATIONS.get('en', {})
            tr = TRANSLATIONS.get(self.current_language, en)
            if hasattr(self.ids, 'transactions_viewer_title'):
                self.ids.transactions_viewer_title.text = tr.get('transactions_viewer', en.get('transactions_viewer', 'Transactions Viewer'))
            if hasattr(self.ids, 'export_to_excel_btn'):
                self.ids.export_to_excel_btn.text = tr.get('export_to_excel', en.get('export_to_excel', 'Export to Excel'))
            if hasattr(self.ids, 'back_to_billing_btn'):
                self.ids.back_to_billing_btn.text = tr.get('back_to_billing', en.get('back_to_billing', 'Back to Billing'))

class AccountDetailsScreen(Screen):
    current_account = ObjectProperty(None)
    current_language = StringProperty('en')  # Default language
    
    def __init__(self, **kwargs):
        super(AccountDetailsScreen, self).__init__(**kwargs)
        self._keyboard = None
    
    def on_enter(self):
        # Bind keyboard events when the screen becomes active
        if self._keyboard:
            self._keyboard.unbind(on_key_down=self._on_key_down)
        self._keyboard = Window.request_keyboard(self._keyboard_closed, self, 'text')
        if self._keyboard:
            self._keyboard.bind(on_key_down=self._on_key_down)
        # Update UI with current language
        self.update_language_ui()
    
    def on_leave(self):
        # Unbind keyboard events when the screen is no longer active
        if hasattr(self, '_keyboard') and self._keyboard:
            self._keyboard.unbind(on_key_down=self._on_key_down)
            self._keyboard = None
    
    def _keyboard_closed(self):
        self._keyboard = None
    
    def _on_key_down(self, keyboard, keycode, text, modifiers):
        # Handle keyboard shortcuts
        if keycode[1] == 'escape':  # Esc - Go back
            self.go_back()
            return True
        elif keycode[1] == 'up':  # Up arrow - Scroll up
            self.scroll_up()
            return True
        elif keycode[1] == 'down':  # Down arrow - Scroll down
            self.scroll_down()
            return True
        return False
    
    def scroll_up(self):
        # Scroll up in the payment history list
        # Smooth scroll up to top of history
        if hasattr(self, 'ids') and hasattr(self.ids, 'payment_history_list'):
            scroll_view = self.ids.payment_history_list.parent
            self._start_smooth_scroll(scroll_view, target=1.0)
    
    def scroll_down(self):
        # Smooth scroll down to bottom of history
        if hasattr(self, 'ids') and hasattr(self.ids, 'payment_history_list'):
            scroll_view = self.ids.payment_history_list.parent
            self._start_smooth_scroll(scroll_view, target=0.0)

    def show_history(self):
        """Scroll the details view to the top where Payment History is visible."""
        try:
            if hasattr(self, 'ids') and hasattr(self.ids, 'payment_history_list'):
                scroll_view = self.ids.payment_history_list.parent
                self._start_smooth_scroll(scroll_view, target=1.0)
        except Exception as e:
            logger.debug(f"show_history error: {e}")

    def show_add_payment(self):
        """Scroll the details view to the add payment section (bottom)."""
        try:
            # Use the same scroll view as the payment history and scroll to bottom
            if hasattr(self, 'ids') and hasattr(self.ids, 'payment_history_list'):
                scroll_view = self.ids.payment_history_list.parent
                self._start_smooth_scroll(scroll_view, target=0.0)
        except Exception as e:
            logger.debug(f"show_add_payment error: {e}")

    def open_date_picker(self):
        """Open date picker for AccountDetailsScreen (same behavior as BillingScreen)."""
        try:
            current = datetime.now()
            if hasattr(self, 'ids') and hasattr(self.ids, 'payment_date_input'):
                try:
                    txt = self.ids.payment_date_input.text
                    if txt:
                        current = datetime.strptime(txt, "%Y-%m-%d")
                except Exception:
                    current = datetime.now()

            years = [str(y) for y in range(current.year - 5, current.year + 6)]
            months = [str(m).zfill(2) for m in range(1, 13)]
            days = [str(d).zfill(2) for d in range(1, 32)]

            content = BoxLayout(orientation='vertical', spacing=dp(8), padding=dp(10))
            grid = GridLayout(cols=3, spacing=dp(6), size_hint_y=None, height=dp(120))

            year_spinner = Spinner(text=str(current.year), values=years)
            month_spinner = Spinner(text=str(current.month).zfill(2), values=months)
            day_spinner = Spinner(text=str(current.day).zfill(2), values=days)

            grid.add_widget(year_spinner)
            grid.add_widget(month_spinner)
            grid.add_widget(day_spinner)
            content.add_widget(grid)

            btns = BoxLayout(size_hint_y=None, height=dp(48), spacing=dp(8))
            ok = Button(text='OK', background_color=(0.2,0.7,0.2,1), color=(1,1,1,1))
            cancel = Button(text='Cancel', background_color=(0.7,0.2,0.2,1), color=(1,1,1,1))
            btns.add_widget(ok)
            btns.add_widget(cancel)
            content.add_widget(btns)

            popup = Popup(title='Select Date', content=content, size_hint=(None, None), size=(dp(360), dp(220)))

            def on_ok(instance):
                y = int(year_spinner.text)
                m = int(month_spinner.text)
                d = int(day_spinner.text)
                try:
                    sel = datetime(year=y, month=m, day=d)
                except Exception:
                    try:
                        sel = datetime(year=y, month=m, day=1)
                    except Exception:
                        sel = datetime.now()
                if hasattr(self, 'ids') and hasattr(self.ids, 'payment_date_input'):
                    self.ids.payment_date_input.text = sel.strftime('%Y-%m-%d')
                popup.dismiss()

            ok.bind(on_release=on_ok)
            cancel.bind(on_release=lambda inst: popup.dismiss())
            popup.open()
        except Exception as e:
            logger.error(f"Error opening date picker (account details): {e}")

    def _start_smooth_scroll(self, scroll_view, target=0.0, duration=0.35):
        """Animate scroll_view.scroll_y to target over duration seconds."""
        try:
            # Cancel any existing animation
            if hasattr(self, '_scroll_ev') and self._scroll_ev:
                self._scroll_ev.cancel()
        except Exception:
            pass

        start = scroll_view.scroll_y
        distance = target - start
        if abs(distance) < 0.001:
            return

        
        steps = max(6, int(duration / 0.02))
        step = 0

        def _step(dt):
            nonlocal step
            step += 1
            t = step / steps
            # simple ease-out
            ease = 1 - (1 - t) * (1 - t)
            scroll_view.scroll_y = start + distance * ease
            if step >= steps:
                try:
                    self._scroll_ev.cancel()
                except Exception:
                    pass
                return False
            return True

        self._scroll_ev = Clock.schedule_interval(_step, 0.02)
    
    def send_test_whatsapp(self):
        """Send a small test WhatsApp message for the currently loaded account.
        Uses the billing screen's scheduler so message sending code is shared.
        """
        try:
            if not hasattr(self, 'current_account') or not self.current_account:
                self.show_error('No account selected to send test message')
                return

            phone = self.current_account.get('phone', '')
            if not phone or not normalize_phone(phone):
                self.show_error('Account has no valid phone number')
                return

            # Build a tiny test payload
            msg_data = {
                'bill_no': f"TEST-{datetime.now().strftime('%Y%m%d%H%M%S')}",
                'party_name': self.current_account.get('name'),
                'phone': phone,
                'net_total': 0.0,
                'items': [{'name': 'Test Message', 'quantity': 1, 'rate': 0}],
                'date': datetime.now().strftime('%Y-%m-%d')
            }

            # Use the billing screen's scheduler to send (safe centralization)
            try:
                app = App.get_running_app()
                if app and hasattr(app, 'sm'):
                    billing = app.sm.get_screen('billing')
                    if hasattr(billing, 'schedule_send_sms'):
                        billing.schedule_send_sms(phone, msg_data, delay=1)
                        self.show_info('WhatsApp send scheduled (check logs/outbox)')
                        return
            except Exception:
                logger.exception('Failed to schedule via billing screen')

            # Fallback: call local scheduler if present on this instance
            try:
                if hasattr(self, 'schedule_send_sms'):
                    self.schedule_send_sms(phone, msg_data, delay=1)
                    self.show_info('WhatsApp send scheduled (fallback)')
                    return
            except Exception:
                logger.exception('Local schedule_send_sms failed')

            # Final fallback: directly open WhatsApp Web
            try:
                import webbrowser
                from urllib.parse import quote_plus
                wa_body = self.build_bill_whatsapp_text(msg_data)
                wa_text = quote_plus(wa_body)
                to_number = normalize_phone(phone)
                wa_url = f"https://api.whatsapp.com/send?phone=+{to_number}&text={wa_text}"
                webbrowser.open(wa_url)
                self.show_info('Opened WhatsApp Web as fallback')
            except Exception:
                logger.exception('All WhatsApp send attempts failed')
                self.show_error('Failed to initiate WhatsApp send')
        except Exception:
            logger.exception('send_test_whatsapp failed')
            self.show_error('Unexpected error while sending test WhatsApp')
    
    def validate_numeric_input(self, input_text, field_name, min_value=0, max_value=None):
        """Validate numeric input and return the float value or show error"""
        try:
            value = float(input_text)
            if value < min_value:
                self.show_error(f"{field_name} must be at least {min_value}")
                return None
            if max_value is not None and value > max_value:
                self.show_error(f"{field_name} must be at most {max_value}")
                return None
            return value
        except ValueError:
            self.show_error(f"Invalid {field_name}. Please enter a valid number.")
            return None
    
    def load_account_details(self, account):
        # Reload the account from disk to ensure we have the freshest balances
        fresh_account = account
        try:
            accounts_file = 'accounts.json'
            if os.path.exists(accounts_file):
                with open(accounts_file, 'r') as f:
                    accounts = json.load(f)
                # Prefer matching by normalized phone if available
                phone_norm = normalize_phone(account.get('phone','')) if account.get('phone') else ''
                if phone_norm:
                    for a in accounts:
                        if normalize_phone(a.get('phone','')) == phone_norm:
                            fresh_account = a
                            break
                else:
                    # Fallback to name match (use normalize_name for robust matching)
                    for a in accounts:
                        try:
                            if normalize_name(a.get('name','')) == normalize_name(account.get('name','')):
                                fresh_account = a
                                break
                        except Exception:
                            # final fallback: safe lowercase compare
                            if str(a.get('name','')).strip().lower() == str(account.get('name','')).strip().lower():
                                fresh_account = a
                                break
        except Exception:
            fresh_account = account

        self.current_account = fresh_account
        
        if not hasattr(self, 'ids'):
            return
        
        # Set customer info
        self.ids.customer_name_label.text = f"[b]{account['name']} ({account.get('type', 'Customer')})[/b]"
        self.ids.phone_label.text = account['phone']
        
        # Set payment date to today
        if hasattr(self.ids, 'payment_date_input'):
            # only set if empty
            if not self.ids.payment_date_input.text:
                self.ids.payment_date_input.text = datetime.now().strftime("%Y-%m-%d")
            try:
                # focus the amount input for quick entry
                if hasattr(self.ids, 'payment_amount_input'):
                    self.ids.payment_amount_input.focus = True
            except Exception:
                pass
        
        # Calculate payment details by recomputing from transactions and payments files
        # This avoids stale/misaligned account fields and ensures payments applied to bills
        try:
            # Prefer matching by phone (most reliable), fallback to name
            acct_phone = normalize_phone(self.current_account.get('phone','')) if self.current_account.get('phone') else ''
        except Exception:
            acct_phone = ''

        # Sum billed amounts from transactions.json for this account
        total_bill = 0.0
        try:
            if os.path.exists('transactions.json'):
                with open('transactions.json', 'r', encoding='utf-8') as f:
                    txs = json.load(f)
                for t in txs:
                    try:
                        # Match by phone if present, otherwise by case-insensitive name
                        # Skip pure Payment transactions when computing total billed amount
                        bt = str(t.get('bill_type','') or '').strip().lower()
                        cat = str(t.get('category','') or '').strip().lower()
                        if bt == 'payment' or cat == 'payment':
                            continue

                        matched = False
                        if acct_phone and normalize_phone(t.get('phone','')) == acct_phone:
                            matched = True
                        elif normalize_name(t.get('party_name') or '') == normalize_name(self.current_account.get('name','') or ''):
                            matched = True
                        if matched:
                            # Only include billed amounts (net_total/total) for sales/bills
                            total_bill += float(t.get('net_total', t.get('total', 0) or 0) or 0)
                    except Exception:
                        continue
        except Exception:
            total_bill = float(self.current_account.get('total_bill', 0) or 0.0)

        # Sum payments from payments.json for this account
        total_paid = 0.0
        try:
            if os.path.exists('payments.json'):
                with open('payments.json', 'r', encoding='utf-8') as f:
                    pays = json.load(f)
                for p in pays:
                    try:
                        # Match payments by normalized phone or by stored customer_name
                        if acct_phone and normalize_phone(p.get('phone','')) == acct_phone:
                            total_paid += float(p.get('amount', 0) or 0)
                        elif normalize_name(p.get('customer_name') or '') == normalize_name(self.current_account.get('name','') or ''):
                            total_paid += float(p.get('amount', 0) or 0)
                    except Exception:
                        continue
        except Exception:
            total_paid = float(self.current_account.get('total_paid', 0) or 0.0)

        # Balance due should never be negative in the UI — if customer overpays, consider current bill cleared
        balance_due = max(0.0, total_bill - total_paid)

        # Compute advance and remaining amounts explicitly
        advance_amount = max(0.0, total_paid - total_bill)
        remaining_payment = max(0.0, total_bill - total_paid)

        # Set display values: show remaining bill (total_bill - total_paid) as 'Total Bill Amount'
        displayed_total = max(0.0, total_bill - total_paid)
        has_activity = (total_bill > 0) or (total_paid > 0)
        if has_activity:
            # Update value labels (renamed in KV to avoid duplicate ids)
            # Displayed 'Total Bill Amount' is the remaining amount after payments
            if hasattr(self.ids, 'total_bill_value_label'):
                self.ids.total_bill_value_label.text = f'Rs. {displayed_total:.2f}'
            if hasattr(self.ids, 'amount_paid_value_label'):
                self.ids.amount_paid_value_label.text = f'Rs. {total_paid:.2f}'
        else:
            # No activity yet: clear the values to avoid showing phantom numbers
            if hasattr(self.ids, 'total_bill_value_label'):
                self.ids.total_bill_value_label.text = ''
            if hasattr(self.ids, 'amount_paid_value_label'):
                self.ids.amount_paid_value_label.text = ''

        # Calculate payment percentage (cap at 100). If no bill exists, show 0% unless payments exist then show 100%.
        if total_bill > 0:
            payment_percentage = min(100.0, (total_paid / total_bill * 100))
        else:
            payment_percentage = 100.0 if total_paid > 0 else 0.0

        # Update the balance due label to include percentage
        if balance_due <= 0:
            # Fully paid (or no outstanding bill)
            self.ids.balance_due_label.color = (0.2, 0.7, 0.2, 1)  # Green for fully paid
            self.ids.balance_due_value_label.color = (0.2, 0.7, 0.2, 1)
            self.ids.balance_due_value_label.text = f'Rs. {balance_due:.2f} ({TRANSLATIONS[self.current_language].get("fully_paid","Fully paid")})'
        elif payment_percentage >= 75:
            self.ids.balance_due_label.color = (0.9, 0.7, 0.2, 1)  # Orange for mostly paid
            self.ids.balance_due_value_label.color = (0.9, 0.7, 0.2, 1)
            self.ids.balance_due_value_label.text = f'Rs. {balance_due:.2f} ({payment_percentage:.1f}% {TRANSLATIONS[self.current_language].get("paid","paid")})'
        elif payment_percentage >= 50:
            self.ids.balance_due_label.color = (0.9, 0.7, 0.2, 1)  # Orange for halfway paid
            self.ids.balance_due_value_label.color = (0.9, 0.7, 0.2, 1)
            self.ids.balance_due_value_label.text = f'Rs. {balance_due:.2f} ({payment_percentage:.1f}% {TRANSLATIONS[self.current_language].get("paid","paid")})'
        else:
            self.ids.balance_due_label.color = (0.8, 0.2, 0.2, 1)  # Red for minimally paid
            self.ids.balance_due_value_label.color = (0.8, 0.2, 0.2, 1)
            self.ids.balance_due_value_label.text = f'Rs. {balance_due:.2f} ({payment_percentage:.1f}% {TRANSLATIONS[self.current_language].get("paid","paid")})'

        # Advance / Remaining display: only show advance when > 0
        if hasattr(self.ids, 'advance_value_label'):
            if advance_amount > 0:
                self.ids.advance_value_label.text = f'Rs. {advance_amount:.2f}'
                self.ids.advance_value_label.color = (0.2, 0.7, 0.2, 1)
            else:
                # hide/clear advance when none exists
                self.ids.advance_value_label.text = ''
        if hasattr(self.ids, 'remaining_value_label'):
            if remaining_payment > 0:
                self.ids.remaining_value_label.text = f'Rs. {remaining_payment:.2f}'
                self.ids.remaining_value_label.color = (0.8, 0.2, 0.2, 1)
            else:
                self.ids.remaining_value_label.text = ''

        # Load payment history
        self.load_payment_history()

        # Get AI suggested payment date (guard if ai_assistant unavailable)
        try:
            if ai_assistant:
                suggested_date = ai_assistant.suggest_payment_date(fresh_account.get('name',''), balance_due)
            else:
                suggested_date = 'N/A'
        except Exception:
            suggested_date = 'N/A'

        # If no activity, indicate that no payments/sales exist; otherwise show suggested payment date
        if not has_activity:
            if hasattr(self.ids, 'ai_payment_date_label'):
                self.ids.ai_payment_date_label.text = TRANSLATIONS[self.current_language].get('no_payments_or_sales','No payments or sales recorded')
        else:
            if hasattr(self.ids, 'ai_payment_date_label'):
                self.ids.ai_payment_date_label.text = f"{TRANSLATIONS[self.current_language]['ai_suggested_payment_date']}: {suggested_date}"

        # Update pay now button and small info labels (Current Balance / Total Paid)
        try:
            if hasattr(self.ids, 'current_balance_label'):
                # Current balance should show remaining due (total_bill - total_paid).
                # Positive => customer owes money; negative => customer has advance.
                curr_bal = float(total_bill or 0) - float(total_paid or 0)
                self.ids.current_balance_label.text = f"Current Balance: Rs. {curr_bal:.2f}"
            if hasattr(self.ids, 'total_paid_label'):
                self.ids.total_paid_label.text = f"Total Paid: Rs. {total_paid:.2f}"
            if hasattr(self.ids, 'pay_now_btn'):
                # Enable Pay Now only if remaining_payment > 0
                has_remaining = remaining_payment > 0
                self.ids.pay_now_btn.disabled = not has_remaining
                # Visual hint
                self.ids.pay_now_btn.opacity = 1.0 if has_remaining else 0.5
        except Exception:
            pass
    
    def load_payment_history(self):
        # Clear the current payment history list
        if not hasattr(self, 'ids') or not hasattr(self.ids, 'payment_history_list'):
            return
            
        self.ids.payment_history_list.clear_widgets()
        
        payments_file = 'payments.json'
        payments = []
        
        # Load payments from file if it exists
        if os.path.exists(payments_file):
            try:
                with open(payments_file, 'r') as f:
                    payments = json.load(f)
            except:
                payments = []
        
        # Filter payments for the current customer (match by phone preferred, fallback to normalized name)
        customer_payments = []
        try:
            target_phone = normalize_phone(self.current_account.get('phone','')) if self.current_account.get('phone') else ''
            target_name_norm = normalize_name(self.current_account.get('name',''))
            for p in payments:
                try:
                    if target_phone and normalize_phone(p.get('phone','')) == target_phone:
                        customer_payments.append(p)
                        continue
                    if normalize_name(p.get('customer_name','')) == target_name_norm:
                        customer_payments.append(p)
                except Exception:
                    continue
        except Exception:
            # Fallback to exact match if normalization unavailable
            customer_payments = [p for p in payments if p.get('customer_name') == self.current_account.get('name') and p.get('phone') == self.current_account.get('phone')]
        
        # Add each payment to the list
        for i, payment in enumerate(customer_payments):
            # Create a container for the payment row
            payment_container = BoxLayout(
                orientation='vertical',
                size_hint_y=None,
                height=dp(70),  # Increased height for better visibility
                spacing=0,
                padding=0
            )
            
            # Create the main payment row
            payment_layout = BoxLayout(
                size_hint_y=None,
                height=dp(48),  # Adjusted height
                spacing=dp(5),
                padding=dp(5)
            )
            
            # Set background color for the payment row - alternating colors (higher contrast)
            bg_color = (1, 1, 1, 1) if i % 2 == 0 else (0.97, 0.97, 0.97, 1)
            
            with payment_layout.canvas.before:
                Color(*bg_color)
                rect = Rectangle(pos=payment_layout.pos, size=payment_layout.size)
            payment_layout.bind(pos=lambda instance, value: setattr(rect, 'pos', value),
                             size=lambda instance, value: setattr(rect, 'size', value))
            
            # Payment date
            date_label = Label(
                text=payment['date'],
                size_hint_x=0.5,
                halign='left',
                valign='middle',
                color=(0, 0, 0, 1),  # Black text for better visibility
                font_size='16sp'  # Increased font size
            )
            date_label.text_size = (date_label.width, None)
            payment_layout.add_widget(date_label)
            
            # Payment amount with emphasis
            amount_label = Label(
                text=f"Rs. {payment['amount']:.2f}",
                size_hint_x=0.5,
                halign='right',
                valign='middle',
                bold=True,
                color=(0.2, 0.7, 0.2, 1),  # Green color for payments
                font_size='16sp'  # Increased font size
            )
            amount_label.text_size = (amount_label.width, None)
            payment_layout.add_widget(amount_label)
            
            # Add the main layout to the container
            payment_container.add_widget(payment_layout)
            
            # Add payment details row
            payment_details_row = BoxLayout(
                size_hint_y=None,
                height=dp(22),
                spacing=dp(5),
                padding=dp(5)
            )
            
            # Use a white background for the details row so the detail text is always readable
            with payment_details_row.canvas.before:
                Color(1, 1, 1, 1)  # White background for maximum contrast
                rect = Rectangle(pos=payment_details_row.pos, size=payment_details_row.size)
            payment_details_row.bind(pos=lambda instance, value: setattr(rect, 'pos', value),
                                 size=lambda instance, value: setattr(rect, 'size', value))
            
            # Payment details text
            random_str = ''.join(random.choices(string.digits, k=4))
            payment_details_text = f"{TRANSLATIONS[self.current_language]['payment_id']}: PAY-{payment['date'].replace('-', '')}-{random_str}"
            payment_details_label = Label(
                text=payment_details_text,
                size_hint_x=1,
                halign='center',
                valign='middle',
                color=(0, 0, 0, 1),  # Black text for readability
                font_size='14sp',  # Slightly larger font size for readability
                italic=False,
                bold=False,
                shorten=False
            )
            payment_details_label.text_size = (payment_details_label.width, None)
            payment_details_row.add_widget(payment_details_label)
            
            payment_container.add_widget(payment_details_row)
            
            self.ids.payment_history_list.add_widget(payment_container)

    def open_pay_now_modal(self):
        """Open a small inline modal to accept a payment for the currently loaded account."""
        try:
            if not hasattr(self, 'current_account') or not self.current_account:
                self.show_error('No account selected')
                return

            # Compute remaining amount (try to use remaining_value_label if available)
            try:
                remaining_text = self.ids.remaining_value_label.text if hasattr(self.ids, 'remaining_value_label') else ''
                # extract numeric characters from label like 'Rs. 1234.00'
                remaining = 0.0
                if remaining_text:
                    cleaned = ''.join(ch for ch in remaining_text if (ch.isdigit() or ch in '.-'))
                    try:
                        remaining = float(cleaned) if cleaned else 0.0
                    except Exception:
                        remaining = 0.0
            except Exception:
                remaining = 0.0

            content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(10))

            # Payment mode
            mode_box = BoxLayout(orientation='horizontal', size_hint_y=None, height=dp(44), spacing=dp(8))
            mode_box.add_widget(Label(text='Payment Mode:', size_hint_x=0.4, halign='right'))
            mode_spinner = Spinner(text='Cash', values=['Cash', 'Online', 'UPI'], size_hint_x=0.6)
            mode_box.add_widget(mode_spinner)
            content.add_widget(mode_box)

            # Date
            date_box = BoxLayout(orientation='horizontal', size_hint_y=None, height=dp(44), spacing=dp(8))
            date_box.add_widget(Label(text='Date:', size_hint_x=0.4, halign='right'))
            date_input = TextInput(text=datetime.now().strftime('%Y-%m-%d'), multiline=False, size_hint_x=0.6)
            date_box.add_widget(date_input)
            content.add_widget(date_box)

            # Amount
            amt_box = BoxLayout(orientation='horizontal', size_hint_y=None, height=dp(44), spacing=dp(8))
            amt_box.add_widget(Label(text='Amount (₹):', size_hint_x=0.4, halign='right'))
            amt_input = TextInput(text=f"{remaining:.2f}" if remaining else '', multiline=False, input_filter='float', size_hint_x=0.6)
            amt_box.add_widget(amt_input)
            content.add_widget(amt_box)

            # Buttons
            btns = BoxLayout(orientation='horizontal', size_hint_y=None, height=dp(48), spacing=dp(8))
            cancel = Button(text='Cancel', background_color=(0.8,0.2,0.2,1))
            confirm = Button(text='Confirm Payment', background_color=(0.2,0.7,0.2,1))
            btns.add_widget(cancel)
            btns.add_widget(confirm)
            content.add_widget(btns)

            popup = Popup(title='Pay Now', content=content, size_hint=(None,None), size=(dp(420), dp(300)))

            def do_cancel(inst):
                popup.dismiss()

            def do_confirm(inst):
                # Validate amount
                amt_text = (amt_input.text or '').strip()
                if not amt_text:
                    self.show_error('Please enter payment amount')
                    return
                try:
                    amt_val = float(amt_text)
                    if amt_val <= 0:
                        self.show_error('Payment amount must be greater than 0')
                        return
                except Exception:
                    self.show_error('Invalid payment amount')
                    return

                pay_date = date_input.text.strip() or datetime.now().strftime('%Y-%m-%d')
                pay_mode = mode_spinner.text


                # Delegate payment persistence and account update to the canonical updater
                try:
                    # update_account_payment will record the payment and update account totals
                    self.update_account_payment(float(amt_val))
                except Exception:
                    logger.exception('update_account_payment failed in pay now flow')

                # Record transaction
                try:
                    # reuse existing transaction recorder
                    self.record_payment_transaction(float(amt_val), pay_date)
                except Exception:
                    logger.exception('record_payment_transaction failed in pay now flow')

                # Refresh UI: reload account from disk if possible
                try:
                    accounts_file = 'accounts.json'
                    fresh_acc = None
                    if os.path.exists(accounts_file):
                        with open(accounts_file, 'r', encoding='utf-8') as f:
                            accounts = json.load(f)
                        # match by phone then name
                        pnorm = normalize_phone(self.current_account.get('phone','')) if self.current_account.get('phone') else ''
                        for a in accounts:
                            try:
                                if pnorm and normalize_phone(a.get('phone','')) == pnorm:
                                    fresh_acc = a
                                    break
                            except Exception:
                                continue
                        if not fresh_acc:
                            for a in accounts:
                                try:
                                    if normalize_name(a.get('name','')) == normalize_name(self.current_account.get('name','')):
                                        fresh_acc = a
                                        break
                                except Exception:
                                    continue
                    if fresh_acc:
                        self.load_account_details(fresh_acc)
                    else:
                        # fallback reload existing
                        self.load_account_details(self.current_account)
                except Exception:
                    logger.exception('Failed reloading account after pay now')

                # Send WhatsApp confirmation message with exact template
                try:
                    phone = self.current_account.get('phone','')
                    # compute remaining balance after payment (preferred via transaction totals)
                    remaining_balance = None
                    try:
                        cust_name = self.current_account.get('name','') if self.current_account else ''
                        total_bill, total_paid = compute_account_totals(cust_name, phone)
                        total_bill = float(total_bill or 0)
                        total_paid = float(total_paid or 0)
                        remaining_balance = float(max(0.0, total_bill - total_paid))
                    except Exception:
                        remaining_balance = None

                    if remaining_balance is None:
                        try:
                            if fresh_acc and 'balance' in fresh_acc:
                                remaining_balance = float(fresh_acc.get('balance',0) or 0)
                            else:
                                af = []
                                if os.path.exists('accounts.json'):
                                    with open('accounts.json','r', encoding='utf-8') as f:
                                        af = json.load(f)
                                for a in af:
                                    try:
                                        if normalize_phone(a.get('phone','')) == normalize_phone(phone):
                                            remaining_balance = float(a.get('balance',0) or 0)
                                            break
                                    except Exception:
                                        continue
                        except Exception:
                            remaining_balance = 0.0
                    if remaining_balance is None:
                        remaining_balance = 0.0

                    if phone and normalize_phone(phone):
                        msg = f"Your payment of ₹{amt_val:.2f} was received on {pay_date}. Remaining balance: ₹{remaining_balance:.2f}."
                        # run sender in background so UI stays responsive
                        Clock.schedule_once(lambda dt: threading.Thread(target=self.send_payment_whatsapp, args=(phone, msg)).start(), 0.5)
                except Exception:
                    logger.exception('Failed scheduling WhatsApp confirmation')

                # Refresh payment history list
                try:
                    self.load_payment_history()
                except Exception:
                    logger.exception('Failed refreshing payment history after pay now')

                popup.dismiss()
                try:
                    self.show_info('Payment recorded successfully')
                except Exception:
                    pass

            cancel.bind(on_release=do_cancel)
            confirm.bind(on_release=do_confirm)
            popup.open()
        except Exception:
            logger.exception('open_pay_now_modal failed')

    def send_payment_whatsapp(self, phone, message_body):
        """Send a simple WhatsApp confirmation message. Uses Twilio if configured, otherwise writes to outbox and opens WhatsApp Web as fallback."""
        try:
            phone_norm = normalize_phone(phone)
            if not phone_norm:
                logger.info('No valid phone for WhatsApp send')
                return
            to_number = phone_norm if phone_norm.startswith('+') else f"+{phone_norm}"

            tw_sid = os.environ.get('TWILIO_ACCOUNT_SID')
            tw_token = os.environ.get('TWILIO_AUTH_TOKEN')
            tw_from_wa = os.environ.get('TWILIO_WHATSAPP_FROM')

            # Try Twilio WhatsApp if configured
            if tw_sid and tw_token and tw_from_wa and requests:
                try:
                    url = f"https://api.twilio.com/2010-04-01/Accounts/{tw_sid}/Messages.json"
                    wa_to = f"whatsapp:{to_number}"
                    wa_from = tw_from_wa if tw_from_wa.startswith('whatsapp:') else f"whatsapp:{tw_from_wa}"
                    data = {'To': wa_to, 'From': wa_from, 'Body': message_body}
                    resp = requests.post(url, data=data, auth=(tw_sid, tw_token), timeout=10)
                    if resp.status_code in (200,201):
                        logger.info(f'WhatsApp sent via Twilio to {to_number}')
                        return
                    else:
                        logger.warning(f'Twilio WhatsApp failed: {resp.status_code} {resp.text}')
                except Exception:
                    logger.exception('Exception while sending WhatsApp via Twilio')

            # Fallback: append to local outbox and open WhatsApp Web
            outbox = 'sms_outbox.json'
            entry = {'to': phone_norm, 'whatsapp_body': message_body, 'timestamp': datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
            try:
                if os.path.exists(outbox):
                    with open(outbox, 'r', encoding='utf-8') as f:
                        arr = json.load(f)
                else:
                    arr = []
                arr.append(entry)
                with open(outbox, 'w', encoding='utf-8') as f:
                    json.dump(arr, f, ensure_ascii=False, indent=2)
                # attempt to open WhatsApp Web for manual send
                try:
                    import webbrowser
                    from urllib.parse import quote_plus
                    wa_text = quote_plus(message_body)
                    wa_url = f"https://api.whatsapp.com/send?phone={to_number}&text={wa_text}"
                    webbrowser.open(wa_url)
                except Exception:
                    logger.exception('WhatsApp Web fallback failed')
            except Exception:
                logger.exception('Failed to write to sms_outbox.json')
        except Exception:
            logger.exception('send_payment_whatsapp failed')
    
    def add_payment(self):
        # Get form values
        if not hasattr(self, 'ids'):
            return
        # Ensure an account is selected
        if not hasattr(self, 'current_account') or not self.current_account:
            self.show_error("No customer selected. Please open account details for the customer before adding a payment.")
            return
            
        payment_amount = self.ids.payment_amount_input.text
        payment_date = self.ids.payment_date_input.text or datetime.now().strftime("%Y-%m-%d")
        
        # Validate inputs
        if not payment_amount:
            self.show_error(TRANSLATIONS[self.current_language]['please_enter_payment_amount'])
            return
        
        payment_value = self.validate_numeric_input(payment_amount, "payment amount", min_value=0.01)
        if payment_value is None:
            return
        
        # Persist payment and update account totals via canonical helper
        try:
            self.update_account_payment(payment_value)
        except Exception:
            logger.exception('update_account_payment failed')
        
        # Record payment transaction (transaction recorder will compute remaining after payment)
        try:
            self.record_payment_transaction(payment_value, payment_date)
        except Exception:
            logger.exception('record_payment_transaction failed')

        # Schedule sending payment confirmation (SMS/WhatsApp) if configured
        try:
            if hasattr(self, 'current_account') and self.current_account and self.current_account.get('phone'):
                # Create a simple bill-like dict for messaging
                msg_data = {
                    'bill_no': f"PAY-{datetime.now().strftime('%Y%m%d%H%M%S')}",
                    'party_name': self.current_account.get('name'),
                    'phone': self.current_account.get('phone'),
                    'net_total': payment_value,
                    'items': [{'name': 'Payment', 'quantity': 1, 'rate': payment_value}],
                    'date': payment_date
                }
                self.schedule_send_sms(self.current_account.get('phone'), msg_data, delay=2)
        except Exception:
            logger.exception("Failed to schedule payment confirmation message")
        
        # Clear form
        try:
            if hasattr(self.ids, 'payment_amount_input'):
                self.ids.payment_amount_input.text = ''
            if hasattr(self.ids, 'payment_date_input'):
                self.ids.payment_date_input.text = datetime.now().strftime("%Y-%m-%d")
        except Exception:
            logger.exception('Failed clearing payment form')
        
        # Reload payment history and summary (this will refresh balances)
        # Reload account details from disk to reflect updated balances
        try:
            # Reload fresh account by phone or name
            accounts_file = 'accounts.json'
            fresh_acc = None
            if os.path.exists(accounts_file):
                with open(accounts_file, 'r', encoding='utf-8') as f:
                    accounts = json.load(f)
                # match by normalized phone first
                if self.current_account and self.current_account.get('phone'):
                    pnorm = normalize_phone(self.current_account.get('phone'))
                    for a in accounts:
                        if normalize_phone(a.get('phone','')) == pnorm:
                            fresh_acc = a
                            break
                if not fresh_acc and self.current_account:
                    for a in accounts:
                        try:
                            if normalize_name(a.get('name','')) == normalize_name(self.current_account.get('name','')):
                                fresh_acc = a
                                break
                        except Exception:
                            # fallback to safe lowercase compare
                            if str(a.get('name','')).strip().lower() == str(self.current_account.get('name','')).strip().lower():
                                fresh_acc = a
                                break
            if fresh_acc:
                self.load_account_details(fresh_acc)
            else:
                # fallback: reload using existing object
                try:
                    self.load_account_details(self.current_account)
                except Exception:
                    logger.exception('Failed loading account details with existing account')
        except Exception:
            logger.exception('Failed reloading account details after adding payment')

        # Also update billing screen indicator immediately
        try:
            app = App.get_running_app()
            if app and hasattr(app, 'sm'):
                billing_screen = app.sm.get_screen('billing')
                if hasattr(billing_screen, 'update_balance_indicator'):
                    billing_screen.update_balance_indicator()
        except Exception:
            pass

        # Show success message
        self.show_info(TRANSLATIONS[self.current_language]['payment_added_successfully'])
    
    def record_payment_transaction(self, amount, date):
        # Record the payment as a transaction with enhanced details
        transactions_file = 'transactions.json'
        transactions = []
        
        # Load existing transactions if file exists
        if os.path.exists(transactions_file):
            try:
                with open(transactions_file, 'r') as f:
                    transactions = json.load(f)
            except:
                transactions = []
        
        # Generate payment number
        prefix = "PAY"
        date_str = datetime.now().strftime("%Y%m%d")
        random_str = ''.join(random.choices(string.digits, k=4))
        payment_no = f"{prefix}-{date_str}-{random_str}"
        
        # Create payment transaction with enhanced details
        payment_transaction = {
            'bill_no': payment_no,
            'date': f"{date} 00:00:00",
            'bill_type': 'Payment',
            'category': 'Payment',
            'party_name': self.current_account['name'],
            'phone': self.current_account['phone'],
            'items': [{'name': 'Payment', 'rate': amount, 'quantity': 1, 
                      'commission': 0, 'amount': amount, 'commission_amount': 0}],
            'total': amount,
            'total_commission': 0,
            'net_total': amount,
            'status': 'Completed',
            'payment_details': {
                'amount': amount,
                'date': date,
                'payment_method': 'Cash',  # Default payment method
                'reference': payment_no
            }
        }
        
        # Compute remaining balance after the caller has persisted the payment (caller is responsible for recording the payment)
        try:
            tb, tp = compute_account_totals(payment_transaction.get('party_name',''), payment_transaction.get('phone',''))
            remaining_after = max(0.0, float(tb or 0) - float(tp or 0))
            payment_transaction['remaining_balance'] = remaining_after
            # also attach to payment_details for easy display
            payment_transaction['payment_details']['remaining_balance'] = remaining_after
        except Exception:
            payment_transaction['remaining_balance'] = None
        # Append the new transaction
        transactions.append(payment_transaction)
        
        # Save back to file
        try:
            with open(transactions_file, 'w') as f:
                json.dump(transactions, f, indent=4)
            logger.info("Payment transaction recorded successfully")
        except Exception as e:
            logger.error(f"Error recording payment transaction: {e}")
            self.show_error(f"Error recording payment transaction: {e}")
            return
        
        # Update AI data (guarded)
        try:
            if ai_assistant:
                try:
                    ai_assistant.transaction_history = transactions
                    if hasattr(ai_assistant, 'save_data'):
                        ai_assistant.save_data()
                except Exception:
                    logger.exception('Failed updating AI transaction history')
        except Exception:
            pass

        # Try to send payment confirmation message (SMS/WhatsApp)
        try:
            if hasattr(self, 'current_account') and self.current_account and self.current_account.get('phone'):
                self.schedule_send_sms(self.current_account.get('phone'), payment_transaction, delay=2)
        except Exception:
            logger.exception("Failed to schedule payment transaction message")
    
    def update_account_payment(self, payment_amount):
        # Update the customer's total paid amount in the accounts file
        # Prefer using the canonical core helper which updates total_paid, recomputes remaining, and persists accounts
        try:
            if not hasattr(self, 'current_account') or not self.current_account:
                return
            name = self.current_account.get('name','')
            phone = self.current_account.get('phone','')
            # Record payment persistently
            try:
                core.record_payment(name, phone, payment_amount)
            except Exception:
                # fallback to local recorder
                try:
                    self.record_payment(name, phone, payment_amount)
                except Exception:
                    logger.exception('Failed recording payment in fallback')

            # Update account totals using core helper
            try:
                updated = core.update_account_after_payment(name, phone, payment_amount)
                # If we have an updated account, reload the details
                if updated:
                    try:
                        self.load_account_details(updated)
                    except Exception:
                        logger.exception('Failed reloading account details after core update')
            except Exception:
                logger.exception('core.update_account_after_payment failed in update_account_payment')
        except Exception:
            logger.exception('update_account_payment failed')
    
    def go_back(self):
        # Switch back to accounts screen
        self.manager.current = 'accounts'

    def delete_current_account(self):
        """Delete the currently loaded account after user confirmation."""
        if not hasattr(self, 'current_account') or not self.current_account:
            try:
                self.show_error('No account selected to delete')
            except Exception:
                logger.warning('No account selected to delete')
            return

        name = self.current_account.get('name','')
        phone = self.current_account.get('phone','')

        # Confirmation popup
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(10))
        content.add_widget(Label(text=f"Delete account for {name}? This will remove the account record.", halign='center'))
        btns = BoxLayout(size_hint_y=None, height=dp(44), spacing=dp(8))
        yes = Button(text='Delete', background_color=(0.8,0.2,0.2,1), color=(1,1,1,1))
        no = Button(text='Cancel', background_color=(0.6,0.6,0.6,1), color=(1,1,1,1))
        btns.add_widget(yes)
        btns.add_widget(no)
        content.add_widget(btns)
        popup = Popup(title='Confirm Delete', content=content, size_hint=(None,None), size=(dp(380), dp(160)))

        def do_delete(instance):
            try:
                accounts_file = 'accounts.json'
                accounts = []
                if os.path.exists(accounts_file):
                    with open(accounts_file, 'r', encoding='utf-8') as f:
                        accounts = json.load(f)
                # filter out matching accounts by phone (preferred) or name
                new_accounts = []
                for acc in accounts:
                    try:
                        if phone and normalize_phone(acc.get('phone','')) == normalize_phone(phone):
                            continue
                        try:
                            if normalize_name(acc.get('name','')) == normalize_name(name):
                                continue
                        except Exception:
                            # fallback to safe lowercase compare
                            if str(acc.get('name','')).strip().lower() == str(name).strip().lower():
                                continue
                    except Exception:
                        pass
                    new_accounts.append(acc)
                with open(accounts_file, 'w', encoding='utf-8') as f:
                    json.dump(new_accounts, f, indent=4, ensure_ascii=False)
                # Refresh accounts screen
                try:
                    accounts_screen = self.manager.get_screen('accounts')
                    if hasattr(accounts_screen, 'load_accounts'):
                        accounts_screen.load_accounts()
                except Exception:
                    pass
                popup.dismiss()
                try:
                    self.show_info(f"Deleted account {name}")
                except Exception:
                    logger.info(f"Deleted account {name}")
                # Go back to accounts list
                try:
                    self.manager.current = 'accounts'
                except Exception:
                    pass
            except Exception:
                logger.exception('Failed deleting account')
                try:
                    self.show_error('Failed to delete account')
                except Exception:
                    pass

        def do_cancel(instance):
            popup.dismiss()

        yes.bind(on_release=do_delete)
        no.bind(on_release=do_cancel)
        popup.open()
    
    def show_error(self, message):
        # Show error popup
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(10))
        content.add_widget(Label(text=message, halign='center', valign='middle', color=(0, 0, 0, 1)))
        
        close_btn = Button(text='OK (Esc)', size_hint_y=None, height=dp(40), 
                          background_color=(0.7, 0.2, 0.2, 1),  # Red background
                          color=(1, 1, 1, 1))  # White text
        content.add_widget(close_btn)
        
        popup = Popup(
            title=TRANSLATIONS[self.current_language]['error'],
            content=content,
            size_hint=(None, None),
            size=(dp(300), dp(150))
        )
        
        close_btn.bind(on_press=popup.dismiss)
        popup.open()
    
    def show_info(self, message):
        # Show info popup
        content = BoxLayout(orientation='vertical', spacing=dp(10), padding=dp(10))
        content.add_widget(Label(text=message, halign='center', valign='middle', color=(0, 0, 0, 1)))
        
        close_btn = Button(text='OK (Esc)', size_hint_y=None, height=dp(40), 
                          background_color=(0.2, 0.6, 0.9, 1),  # Blue background
                          color=(1, 1, 1, 1))  # White text
        content.add_widget(close_btn)
        
        popup = Popup(
            title=TRANSLATIONS[self.current_language]['information'],
            content=content,
            size_hint=(None, None),
            size=(dp(300), dp(150))
        )
        
        close_btn.bind(on_press=popup.dismiss)
        popup.open()
    
    def update_language_ui(self):
        # Update UI elements with current language (safe lookups)
        if hasattr(self, 'ids'):
            en = TRANSLATIONS.get('en', {})
            tr = TRANSLATIONS.get(self.current_language, en)

            # Update labels and buttons (guard each id in case KV doesn't define it)
            if hasattr(self.ids, 'customer_payment_details_title'):
                self.ids.customer_payment_details_title.text = tr.get('customer_payment_details', en.get('customer_payment_details', 'Customer Payment Details'))
            if hasattr(self.ids, 'payment_summary_label'):
                self.ids.payment_summary_label.text = tr.get('payment_summary', en.get('payment_summary', 'Payment Summary'))
            if hasattr(self.ids, 'total_bill_amount_label'):
                self.ids.total_bill_amount_label.text = tr.get('total_bill_amount', en.get('total_bill_amount', 'Total Bill Amount'))
            if hasattr(self.ids, 'amount_paid_label'):
                self.ids.amount_paid_label.text = tr.get('amount_paid', en.get('amount_paid', 'Amount Paid'))
            if hasattr(self.ids, 'balance_due_label'):
                self.ids.balance_due_label.text = tr.get('balance_due', en.get('balance_due', 'Balance Due'))
            if hasattr(self.ids, 'ai_payment_date_label'):
                self.ids.ai_payment_date_label.text = tr.get('ai_suggested_payment_date', en.get('ai_suggested_payment_date', 'AI Suggested Payment Date: Not available'))
            if hasattr(self.ids, 'payment_history_label'):
                self.ids.payment_history_label.text = tr.get('payment_history', en.get('payment_history', 'Payment History'))
            if hasattr(self.ids, 'add_payment_label'):
                self.ids.add_payment_label.text = tr.get('add_payment', en.get('add_payment', 'Add New Payment'))
            if hasattr(self.ids, 'payment_amount_label'):
                self.ids.payment_amount_label.text = tr.get('payment_amount', en.get('payment_amount', 'Payment Amount'))
            if hasattr(self.ids, 'payment_date_label'):
                self.ids.payment_date_label.text = tr.get('payment_date', en.get('payment_date', 'Payment Date'))
            if hasattr(self.ids, 'add_payment_btn'):
                self.ids.add_payment_btn.text = tr.get('add_payment', en.get('add_payment', 'Add Payment'))
            if hasattr(self.ids, 'back_to_accounts_btn'):
                self.ids.back_to_accounts_btn.text = tr.get('back_to_accounts', en.get('back_to_accounts', 'Back to Accounts'))

class BillingApp(App):
    current_language = StringProperty('en')  # Default language
    
    def build(self):
        # Set window to be resizable (not fullscreen)
        Window.size = (1200, 800)
        
        # Create screen manager with fade transition
        self.sm = ScreenManager(transition=FadeTransition())
        
        # Add screens
        self.sm.add_widget(BillingScreen(name='billing'))
        self.sm.add_widget(AccountsScreen(name='accounts'))
        self.sm.add_widget(TransactionsScreen(name='transactions'))
        self.sm.add_widget(AccountDetailsScreen(name='account_details'))
        
        # Set window close handler
        Window.bind(on_request_close=self.on_request_close)
        
        return self.sm
    
    def on_request_close(self, *args):
        # Show confirmation dialog before closing
        content = BoxLayout(orientation='vertical', spacing=10, padding=10)
        
        content.add_widget(Label(
            text=TRANSLATIONS[self.current_language]['are_you_sure_to_exit'],
            font_size='18sp',
            color=(0, 0, 0, 1)
        ))
        
        button_layout = BoxLayout(size_hint_y=None, height=50, spacing=10)
        
        yes_btn = Button(
            text=TRANSLATIONS[self.current_language]['yes'],
            background_color=(0.8, 0.2, 0.2, 1),
            color=(1, 1, 1, 1)
        )
        no_btn = Button(
            text=TRANSLATIONS[self.current_language]['no'],
            background_color=(0.2, 0.6, 0.9, 1),
            color=(1, 1, 1, 1)
        )
        
        button_layout.add_widget(yes_btn)
        button_layout.add_widget(no_btn)
        content.add_widget(button_layout)
        
        popup = Popup(
            title=TRANSLATIONS[self.current_language]['confirm_exit'],
            content=content,
            size_hint=(None, None),
            size=(300, 200)
        )
        
        def on_yes(instance):
            popup.dismiss()
            self.stop()
        
        def on_no(instance):
            popup.dismiss()
        
        yes_btn.bind(on_press=on_yes)
        no_btn.bind(on_press=on_no)
        
        popup.open()
        return True  # Prevent immediate close
    
    def on_stop(self):
        # Clean up when the app stops
        # Unbind all keyboards in all screens
        if hasattr(self, 'sm') and self.sm:
            for screen in self.sm.screens:
                if hasattr(screen, '_keyboard') and screen._keyboard:
                    screen._keyboard.unbind(on_key_down=screen._on_key_down)
                    screen._keyboard = None
        # Close all popups
        for widget in Window.children:
            if isinstance(widget, Popup):
                widget.dismiss()
        # Properly stop the event loop
        try:
            EventLoop.stop()
        except Exception:
            # Fallback: set exit flag if stop is not available
            try:
                EventLoop.exit = True
            except Exception:
                pass

# Define the KV language string after all classes are defined
KV_LANG = '''
#:kivy 2.0.0
<Label>:
    color: 0, 0, 0, 1  # Black text with full opacity
    font_size: '16sp'  # Slightly smaller default font size for better layout
    text_size: self.width, None  # Enable text wrapping
    valign: 'middle'
    halign: 'left'
    markup: False  # Enabled only where needed explicitly
    bold: False  # Default to non-bold; use bold on headers only

<TextInput>:
    font_size: '18sp'  # Increased font size
    background_color: 0.9, 0.9, 0.9, 0.7  # Lighter background with better opacity
    foreground_color: 0, 0, 0, 1  # Black text with full opacity
    size_hint_y: None
    height: '45dp'
    padding: [12, 5]
    multiline: False

<Button>:
    font_size: '16sp'
    color: 1, 1, 1, 1  # White text with full opacity
    background_normal: ''
    size_hint_y: None
    height: '48dp'
    padding: [12, 6]
    bold: True

<Spinner>:
    font_size: '18sp'  # Increased font size
    color: 0, 0, 0, 1  # Black text with full opacity
    background_normal: ''
    size_hint_y: None
    height: '45dp'
    padding: [12, 5]

<SpinnerOption@Button>:
    # Ensure dropdown options use dark text so they're visible on light backgrounds
    color: 0, 0, 0, 1
    background_normal: ''
    background_color: 1, 1, 1, 1
    font_size: '16sp'
    size_hint_y: None
    height: '40dp'
    padding: [10, 8]
    canvas.before:
        Color:
            rgba: 1, 1, 1, 1
        Rectangle:
            pos: self.pos
            size: self.size

# Custom styled buttons
<ColorfulButton@Button>:
    background_color: 0.2, 0.6, 0.9, 1  # Blue background
    color: 1, 1, 1, 1  # White text
    canvas.before:
        Color:
            rgba: 0.9, 0.9, 0.9, 0.3
        Rectangle:
            pos: self.pos
            size: self.size
        Color:
            rgba: 0.9, 0.9, 0.9, 0.1
        Line:
            width: 1
            rectangle: (self.x, self.y, self.width, self.height)

<ColoredSpinner@Spinner>:
    # Simple styled Spinner to match app theme
    background_normal: ''
    background_color: 0.95, 0.95, 1, 1
    color: 0, 0, 0, 1
    size_hint_y: None
    height: '44dp'

<GreenButton@Button>:
    background_color: 0.2, 0.7, 0.2, 1  # Green background
    color: 1, 1, 1, 1  # White text
    canvas.before:
        Color:
            rgba: 0.9, 0.9, 0.9, 0.3
        Rectangle:
            pos: self.pos
            size: self.size
        Color:
            rgba: 0.9, 0.9, 0.9, 0.1
        Line:
            width: 1
            rectangle: (self.x, self.y, self.width, self.height)

<RedButton@Button>:
    background_color: 0.8, 0.2, 0.2, 1  # Red background
    color: 1, 1, 1, 1  # White text
    canvas.before:
        Color:
            rgba: 0.9, 0.9, 0.9, 0.3
        Rectangle:
            pos: self.pos
            size: self.size
        Color:
            rgba: 0.9, 0.9, 0.9, 0.1
        Line:
            width: 1
            rectangle: (self.x, self.y, self.width, self.height)

<PurpleButton@Button>:
    background_color: 0.6, 0.2, 0.8, 1  # Purple background
    color: 1, 1, 1, 1  # White text
    canvas.before:
        Color:
            rgba: 0.9, 0.9, 0.9, 0.3
        Rectangle:
            pos: self.pos
            size: self.size
        Color:
            rgba: 0.9, 0.9, 0.9, 0.1
        Line:
            width: 1
            rectangle: (self.x, self.y, self.width, self.height)

<OrangeButton@Button>:
    background_color: 0.9, 0.5, 0.1, 1  # Orange background
    color: 1, 1, 1, 1  # White text
    canvas.before:
        Color:
            rgba: 0.9, 0.9, 0.9, 0.3
        Rectangle:
            pos: self.pos
            size: self.size
        Color:
            rgba: 0.9, 0.9, 0.9, 0.1
        Line:
            width: 1
            rectangle: (self.x, self.y, self.width, self.height)

# Custom styled layouts
<ColorfulBoxLayout@BoxLayout>:
    canvas.before:
        Color:
            rgba: 1, 1, 1, 1
        Rectangle:
            pos: self.pos
            size: self.size
        Color:
            rgba: 0.9, 0.9, 0.9, 0.3
        Line:
            width: 1
            rectangle: (self.x, self.y, self.width, self.height)

<HeaderBoxLayout@BoxLayout>:
    size_hint_y: None
    height: '60dp'
    canvas.before:
        Color:
            rgba: 0.2, 0.6, 0.9, 1
        Rectangle:
            pos: self.pos
            size: self.size

<BillingScreen>:
    bill_no: str(root.bill_no)
    items: root.items
    total: root.total
    total_commission: root.total_commission
    net_total: root.net_total
    current_language: root.current_language
    BoxLayout:
        orientation: 'vertical'
        padding: 10
        spacing: 10
        canvas.before:
            Color:
                rgba: 1, 1, 1, 1  # White background
            Rectangle:
                pos: self.pos
                size: self.size
        # --- Top Header Section ---
        HeaderBoxLayout:
            Label:
                text: "MATIN IDRIS BAGWAN"
                font_size: '28sp'
                bold: True
                color: 1, 1, 1, 1  # White text
                size_hint_x: 0.7
            ColoredSpinner:
                id: language_spinner
                text: 'English' if root.current_language == 'en' else 'हिंदी'
                values: ['English', 'हिंदी']
                background_color: 0.5, 0.8, 1, 0.7
                color: 0, 0, 0, 1
                size_hint_x: 0.3
                on_text: root.on_language_change(self.text)
        # --- Main Content Area ---
        BoxLayout:
            orientation: 'horizontal'
            spacing: 10
            padding: [10, 0]
            # --- Left Panel ---
            ScrollView:
                size_hint_x: 0.4
                ColorfulBoxLayout:
                    orientation: 'vertical'
                    size_hint_y: None
                    height: self.minimum_height
                    spacing: 10
                    padding: 10
                    # --- Bill Details Section (Top Left) ---
                    ColorfulBoxLayout:
                        orientation: 'vertical'
                        size_hint_y: None
                        height: self.minimum_height
                        padding: 10
                        spacing: 10
                        Label:
                            id: bill_details_label
                            text: 'Bill Details'
                            font_size: '20sp'
                            bold: True
                            color: 0.2, 0.6, 0.9, 1  # Blue text
                            size_hint_y: None
                            height: '30dp'
                        GridLayout:
                            cols: 2
                            size_hint_y: None
                            height: self.minimum_height
                            spacing: 10
                            Label:
                                text: 'Bill No:'
                                halign: 'right'
                                color: 0, 0, 0, 1
                            TextInput:
                                id: bill_no_input
                                text: root.bill_no
                                disabled: True
                                background_color: 0.8, 0.8, 0.8, 0.7
                                foreground_color: 0, 0, 0, 1
                            Label:
                                text: 'Bill Type:'
                                halign: 'right'
                                color: 0, 0, 0, 1
                            ColoredSpinner:
                                id: bill_type_spinner
                                text: 'Customer'
                                values: ['Customer', 'Purchaser']
                                background_color: 0.5, 0.8, 1, 0.7
                                color: 0, 0, 0, 1
                            Label:
                                text: 'Category:'
                                halign: 'right'
                                color: 0, 0, 0, 1
                            ColoredSpinner:
                                id: category_spinner
                                text: 'White Bill (Record in Excel)'
                                values: ['White Bill (Record in Excel)', 'Black Bill (Only Transaction)']
                                background_color: 0.9, 0.9, 0.9, 0.7
                                color: 0, 0, 0, 1
                            Label:
                                text: 'Customer/Party Name:'
                                halign: 'right'
                                color: 0, 0, 0, 1
                            TextInput:
                                id: party_name_input
                                multiline: False
                                foreground_color: 0, 0, 0, 1
                                background_color: 0.9, 0.9, 0.9, 0.7
                                on_text: root.generate_ai_suggestions()
                            Label:
                                text: 'Phone (Optional):'
                                halign: 'right'
                                color: 0, 0, 0, 1
                            TextInput:
                                id: phone_input
                                multiline: False
                                input_type: 'number'
                                foreground_color: 0, 0, 0, 1
                                background_color: 0.9, 0.9, 0.9, 0.7
                            # Balance indicator (updated live)
                            Label:
                                id: account_balance_indicator
                                text: ''
                                size_hint_y: None
                                height: '24dp'
                                halign: 'left'
                                color: 0, 0, 0, 1
                    # --- AI Suggestions Section ---
                    ColorfulBoxLayout:
                        orientation: 'vertical'
                        size_hint_y: None
                        height: self.minimum_height
                        padding: 10
                        spacing: 5
                        Label:
                            text: 'AI Suggestions'
                            font_size: '18sp'
                            bold: True
                            color: 0.2, 0.7, 0.2, 1  # Green text
                            size_hint_y: None
                            height: '30dp'
                        Label:
                            id: ai_suggestions_label
                            text: 'No AI suggestions available'
                            size_hint_y: None
                            height: '30dp'
                            color: 0.2, 0.7, 0.2, 1  # Green text
                            italic: True
                    # --- Add Item Section (Middle Left) ---
                    ColorfulBoxLayout:
                        orientation: 'vertical'
                        size_hint_y: None
                        height: self.minimum_height
                        padding: 10
                        spacing: 10
                        Label:
                            id: add_item_label
                            text: 'Add Item'
                            font_size: '20sp'
                            bold: True
                            color: 0.2, 0.6, 0.9, 1  # Blue text
                            size_hint_y: None
                            height: '40dp'
                        GridLayout:
                            cols: 2
                            spacing: 10
                            row_default_height: '50dp'
                            padding: 10
                            size_hint_y: None
                            height: self.minimum_height
                            Label:
                                id: item_label
                                text: 'Item (Type):'
                                color: 0, 0, 0, 1
                            BoxLayout:
                                orientation: 'horizontal'
                                spacing: 5
                                TextInput:
                                    id: item_input
                                    multiline: False
                                    foreground_color: 0, 0, 0, 1
                                    background_color: 0.9, 0.9, 0.9, 0.7
                                    readonly: False
                                    on_text: root.on_item_input_text(self.text)
                                    on_text_validate: root.on_item_input_enter()
                                Button:
                                    text: '▼'
                                    size_hint_x: None
                                    width: '30dp'
                                    on_release: root.show_item_selection_popup()
                                    background_color: 0.4, 0.7, 0.2, 0.7
                                    color: 0, 0, 0, 1
                            Label:
                                id: rate_label
                                text: 'Rate (Per Unit):'
                                color: 0, 0, 0, 1
                            TextInput:
                                id: rate_input
                                multiline: False
                                input_filter: 'float'
                                foreground_color: 0, 0, 0, 1
                                background_color: 0.9, 0.9, 0.9, 0.7
                                on_text: root.update_item_amount()
                            Label:
                                id: quantity_label
                                text: 'Quantity:'
                                color: 0, 0, 0, 1
                            TextInput:
                                id: qty_input
                                multiline: False
                                input_filter: 'float'
                                foreground_color: 0, 0, 0, 1
                                background_color: 0.9, 0.9, 0.9, 0.7
                                on_text: root.update_item_amount()
                            Label:
                                id: commission_label
                                text: 'Commission (%):'
                                color: 0, 0, 0, 1
                            TextInput:
                                id: comm_input
                                multiline: False
                                input_filter: 'float'
                                text: '0.00'
                                foreground_color: 0, 0, 0, 1
                                background_color: 0.9, 0.9, 0.9, 0.7
                        GreenButton:
                            text: 'Add Item (Ctrl+A)'
                            size_hint_y: None
                            height: '50dp'
                            on_release: root.add_item()
                    # --- Action Buttons Section (Bottom Left) ---
                    ColorfulBoxLayout:
                        orientation: 'vertical'
                        size_hint_y: None
                        height: self.minimum_height
                        spacing: 10
                        padding: 10
                        PurpleButton:
                            id: account_manager_btn
                            text: 'Account Manager (Ctrl+M)'
                            on_release: root.open_accounts_manager()
                        OrangeButton:
                            id: view_transactions_btn
                            text: 'View Transactions (Ctrl+T)'
                            on_release: root.open_transactions_viewer()
                        RedButton:
                            id: remove_last_item_btn
                            text: 'Remove Last Item (Ctrl+R)'
                            on_release: root.remove_last_item()
                        GreenButton:
                            id: new_bill_btn
                            text: 'New Bill (Ctrl+N)'
                            on_release: root.new_bill()
                        ColorfulButton:
                            id: save_print_btn
                            text: 'Save & Print (Ctrl+S)'
                            on_release: root.save_and_print()
                        PurpleButton:
                            id: direct_print_btn
                            text: 'Direct Print (Ctrl+P)'
                            on_release: root.direct_print()
                        RedButton:
                            id: exit_app_btn
                            text: 'Exit App (Ctrl+Q)'
                            on_release: root.exit_app()
            # --- Right Panel (Bill Preview) ---
            ColorfulBoxLayout:
                orientation: 'vertical'
                size_hint_x: 0.6
                padding: 10
                spacing: 10
                # Preview Title
                HeaderBoxLayout:
                    Label:
                        id: bill_preview_label
                        text: "BILL PREVIEW"
                        font_size: '20sp'
                        bold: True
                        color: 1, 1, 1, 1  # White text
                        halign: 'center'
                # List Header
                ColorfulBoxLayout:
                    size_hint_y: None
                    height: '50dp'
                    Label:
                        id: item_header_label
                        text: "Item"
                        bold: True
                        color: 0, 0, 0, 1
                        size_hint_x: 0.4
                        font_size: '18sp'
                    Label:
                        id: quantity_header_label
                        text: "Quantity"
                        bold: True
                        color: 0, 0, 0, 1
                        size_hint_x: 0.15
                        font_size: '18sp'
                    Label:
                        id: rate_header_label
                        text: "Rate"
                        bold: True
                        color: 0, 0, 0, 1
                        size_hint_x: 0.15
                        font_size: '18sp'
                    Label:
                        id: comm_header_label
                        text: "Comm"
                        bold: True
                        color: 0, 0, 0, 1
                        size_hint_x: 0.15
                        font_size: '18sp'
                    Label:
                        id: amount_header_label
                        text: "Amount"
                        bold: True
                        color: 0, 0, 0, 1
                        size_hint_x: 0.15
                        font_size: '18sp'
                # Scrollable list of items
                ScrollView:
                    id: item_scroll
                    GridLayout:
                        id: item_list
                        cols: 1
                        size_hint_y: None
                        height: self.minimum_height
                        row_default_height: '70dp'
                        spacing: 2
                # Summary
                ColorfulBoxLayout:
                    orientation: 'vertical'
                    size_hint_y: None
                    height: '180dp'
                    padding: 10
                    spacing: 10
                    BoxLayout:
                        Label:
                            id: total_label
                            text: 'Total:'
                            size_hint_x: 0.7
                            halign: 'right'
                            bold: True
                            color: 0, 0, 0, 1
                            font_size: '18sp'
                        Label:
                            text: f'Rs. {root.total:.2f}'
                            size_hint_x: 0.3
                            halign: 'right'
                            color: 0, 0, 0, 1
                            font_size: '18sp'
                    BoxLayout:
                        Label:
                            id: total_commission_label
                            text: 'Total Commission:'
                            size_hint_x: 0.7
                            halign: 'right'
                            bold: True
                            color: 0, 0, 0, 1
                            font_size: '18sp'
                        Label:
                            text: f'Rs. {root.total_commission:.2f}'
                            size_hint_x: 0.3
                            halign: 'right'
                            color: 0, 0, 0, 1
                            font_size: '18sp'
                    BoxLayout:
                        Label:
                            id: net_total_label
                            text: 'Net Total:'
                            size_hint_x: 0.7
                            halign: 'right'
                            bold: True
                            color: 0, 0, 0, 1
                            font_size: '20sp'
                        Label:
                            text: f'Rs. {root.net_total:.2f}'
                            size_hint_x: 0.3
                            halign: 'right'
                            bold: True
                            color: 0, 0, 0, 1
                            font_size: '20sp'

<AccountsScreen>:
    current_language: root.current_language
    BoxLayout:
        orientation: 'vertical'
        padding: 10
        spacing: 10
        # Simplified clean background
        canvas.before:
            Color:
                rgba: 1, 1, 1, 1
            Rectangle:
                pos: self.pos
                size: self.size
        # Header
        HeaderBoxLayout:
            Label:
                id: account_manager_title
                text: "Account Manager"
                font_size: '24sp'
                bold: True
                color: 1, 1, 1, 1  # White text
                size_hint_x: 0.85
            # Make Back easily accessible in the header so it never gets clipped off-screen
            Button:
                text: 'Back'
                size_hint_x: None
                width: '140dp'
                font_size: '16sp'
                background_color: 0.2, 0.6, 0.9, 1
                color: 1, 1, 1, 1
                on_release: root.manager.current = 'billing'
        # Content: Horizontal layout for form and list
        BoxLayout:
            orientation: 'horizontal'
            spacing: 10
            # Account List (left)
            ColorfulBoxLayout:
                orientation: 'vertical'
                size_hint_x: 0.6
                padding: 5
                ScrollView:
                    id: account_scroll
                    GridLayout:
                        id: account_list
                        cols: 1
                        size_hint_y: None
                        height: self.minimum_height
                        row_default_height: '100dp'
                        spacing: 5
            # Account Form (right)
            ColorfulBoxLayout:
                orientation: 'vertical'
                size_hint_x: 0.4
                padding: 10
                spacing: 10
                # Form content
                ColorfulBoxLayout:
                    orientation: 'vertical'
                    padding: 10
                    spacing: 10
                    Label:
                        id: add_new_account_label
                        text: 'Account'
                        font_size: '20sp'
                        bold: True
                        color: 0.2, 0.2, 0.2, 1
                        size_hint_y: None
                        height: '40dp'
                    GridLayout:
                        cols: 2
                        spacing: 10
                        size_hint_y: None
                        height: self.minimum_height
                        Label:
                            id: account_type_label
                            text: 'Account Type:'
                            halign: 'right'
                            color: 0, 0, 0, 1
                            bold: True
                        ColoredSpinner:
                            id: account_type_spinner
                            text: 'Customer'
                            values: ['Customer', 'Supplier']
                            background_color: 0.5, 0.8, 1, 0.7
                            color: 0, 0, 0, 1
                        Label:
                            id: customer_name_label
                            text: 'Customer Name:'
                            halign: 'right'
                            color: 0, 0, 0, 1
                            bold: True
                        TextInput:
                            id: customer_name_input
                            multiline: False
                            foreground_color: 0, 0, 0, 1
                            background_color: 0.9, 0.9, 0.9, 0.7
                        Label:
                            id: phone_number_label
                            text: 'Phone Number:'
                            halign: 'right'
                            color: 0, 0, 0, 1
                            bold: True
                        TextInput:
                            id: phone_input
                            multiline: False
                            input_type: 'number'
                            foreground_color: 0, 0, 0, 1
                            background_color: 0.9, 0.9, 0.9, 0.7
                        Label:
                            id: initial_balance_label
                            text: 'Initial Balance:'
                            halign: 'right'
                            color: 0, 0, 0, 1
                            bold: True
                        TextInput:
                            id: balance_input
                            multiline: False
                            input_filter: 'float'
                            text: '0.00'
                            foreground_color: 0, 0, 0, 1
                            background_color: 0.95, 0.95, 0.95, 1
                    GreenButton:
                        id: save_account_btn
                        text: 'Save Account'
                        size_hint_y: None
                        height: '50dp'
                        on_release: root.save_account()
                    # Account history (recent payments)
                    Label:
                        text: 'Recent History'
                        size_hint_y: None
                        height: '24dp'
                        color: 0.2,0.2,0.2,1
                    ScrollView:
                        size_hint_y: None
                        height: dp(120)
                        GridLayout:
                            id: account_history_list
                            cols: 1
                            size_hint_y: None
                            height: self.minimum_height
                            row_default_height: '30dp'
                            spacing: 4
        # (Back button moved to header for reliable visibility)

<TransactionsScreen>:
    current_language: root.current_language
    BoxLayout:
        orientation: 'vertical'
        padding: 10
        spacing: 10
        canvas.before:
            Color:
                rgba: 0.9, 0.95, 1, 1  # Light blue background
            Rectangle:
                pos: self.pos
                size: self.size
        # Header
        HeaderBoxLayout:
            Label:
                id: transactions_viewer_title
                text: "Transactions Viewer"
                font_size: '24sp'
                bold: True
                color: 1, 1, 1, 1  # White text
        # Toolbar: centered Search / Filter / Sort / Export
        BoxLayout:
            size_hint_y: None
            height: '52dp'
            padding: [16, 6, 16, 6]
            spacing: 10
            anchor_x: 'center'
            TextInput:
                id: transactions_search_input
                hint_text: 'Search bill no, customer, date or amount...'
                multiline: False
                on_text: root.on_search_text(self.text)
                size_hint_x: 0.58
                background_color: 1,1,1,1
            Button:
                id: transactions_filter_btn
                text: root.filter_status
                size_hint_x: 0.14
                background_color: 1, 1, 1, 1
                color: 0, 0, 0, 1
                on_release: root.open_filter_popup()
            Button:
                id: transactions_sort_btn
                text: root.sort_by
                size_hint_x: 0.12
                background_color: 1, 1, 1, 1
                color: 0, 0, 0, 1
                on_release: root.open_sort_popup()
            BoxLayout:
                size_hint_x: 0.16
                spacing: 6
                Button:
                    text: 'Refresh'
                    font_size: '14sp'
                    size_hint_x: 0.33
                    background_color: 1,1,1,1
                    color: 0,0,0,1
                    on_release: root.load_transactions()
                # Add button removed — transactions are historical and payments should be made via Customer Account
                Button:
                    id: export_to_excel_btn
                    text: 'Export'
                    bold: True
                    font_size: '14sp'
                    background_color: 1,1,1,1
                    color: 0,0,0,1
                    size_hint_x: 0.33
                    on_release: root.export_to_excel()
        # Transactions List (scrollable)
        ColorfulBoxLayout:
            orientation: 'vertical'
            size_hint_y: 1
            padding: 4
            ScrollView:
                id: transactions_scroll
                GridLayout:
                    id: transactions_list
                    cols: 1
                    size_hint_y: None
                    height: self.minimum_height
                    row_default_height: '68dp'
                    spacing: 4
                    padding: [4,4,4,4]
        # Back Button with improved spacing
        BoxLayout:
            size_hint_y: None
            height: '64dp'
            padding: [0,10]
            Button:
                id: back_to_billing_btn
                text: 'Back to Billing (Esc)'
                bold: True
                font_size: '16sp'
                size_hint_x: None
                width: '220dp'
                on_release: root.go_back()

<AccountDetailsScreen>:
    current_language: root.current_language
    BoxLayout:
        orientation: 'vertical'
        padding: 15
        spacing: 15
        canvas.before:
            Color:
                rgba: 0.95, 0.95, 1, 1  # Light blue background
            Rectangle:
                pos: self.pos
                size: self.size
        
        # Header Section
        BoxLayout:
            size_hint_y: None
            height: 70
            padding: 10
            canvas.before:
                Color:
                    rgba: 0.2, 0.6, 0.9, 1  # Blue header
                Rectangle:
                    pos: self.pos
                    size: self.size
            Label:
                id: customer_payment_details_title
                text: "Customer Payment Details"
                font_size: '24sp'
                bold: True
                color: 1, 1, 1, 1  # White text
                halign: 'center'
                valign: 'middle'
        # Quick tabs (Payment History)
        BoxLayout:
            size_hint_y: None
            height: '48dp'
            spacing: 10
            padding: [4, 4]
            ColorfulButton:
                text: 'Payment History'
                size_hint_x: None
                width: '160dp'
                on_release: root.show_history()
        
        # Main Content Area
        ScrollView:
            do_scroll_x: False
            do_scroll_y: True
            BoxLayout:
                orientation: 'vertical'
                size_hint_y: None
                height: self.minimum_height
                padding: 5
                spacing: 20
                
                # Customer Info Section
                BoxLayout:
                    orientation: 'vertical'
                    size_hint_y: None
                    height: self.minimum_height
                    padding: 15
                    spacing: 10
                    canvas.before:
                        Color:
                            rgba: 1, 1, 1, 1  # White background
                        Rectangle:
                            pos: self.pos
                            size: self.size
                        Color:
                            rgba: 0.9, 0.9, 0.9, 0.5  # Light border
                        Line:
                            width: 1.5
                            rectangle: (self.x, self.y, self.width, self.height)
                    
                    Label:
                        text: 'Customer Information'
                        font_size: '20sp'
                        bold: True
                        color: 0.2, 0.6, 0.9, 1  # Blue text
                        size_hint_y: None
                        height: 40
                        halign: 'center'
                    
                    GridLayout:
                        cols: 2
                        spacing: 15
                        row_default_height: 40
                        size_hint_y: None
                        height: self.minimum_height
                        
                        Label:
                            text: 'Customer Name:'
                            halign: 'right'
                            bold: True
                            color: 0, 0, 0, 1
                            font_size: '16sp'
                        Label:
                            id: customer_name_label
                            text: ''
                            halign: 'left'
                            color: 0, 0, 0, 1
                            font_size: '16sp'
                            markup: True
                            
                        Label:
                            text: 'Phone Number:'
                            halign: 'right'
                            bold: True
                            color: 0, 0, 0, 1
                            font_size: '16sp'
                        Label:
                            id: phone_label
                            text: ''
                            halign: 'left'
                            color: 0, 0, 0, 1
                            font_size: '16sp'
                
                # Payment Summary Section
                BoxLayout:
                    orientation: 'vertical'
                    size_hint_y: None
                    height: self.minimum_height
                    padding: 15
                    spacing: 10
                    canvas.before:
                        Color:
                            rgba: 1, 1, 1, 1  # White background
                        Rectangle:
                            pos: self.pos
                            size: self.size
                        Color:
                            rgba: 0.9, 0.9, 0.9, 0.5  # Light border
                        Line:
                            width: 1.5
                            rectangle: (self.x, self.y, self.width, self.height)
                    
                    Label:
                        id: payment_summary_label
                        text: 'Payment Summary'
                        font_size: '20sp'
                        bold: True
                        color: 0.2, 0.6, 0.9, 1  # Blue text
                        size_hint_y: None
                        height: 40
                        halign: 'center'
                    
                    GridLayout:
                        cols: 2
                        spacing: 15
                        row_default_height: 40
                        size_hint_y: None
                        height: self.minimum_height
                        
                        Label:
                            id: total_bill_amount_label
                            text: 'Total Bill Amount:'
                            halign: 'right'
                            bold: True
                            color: 0, 0, 0, 1
                            font_size: '16sp'
                        Label:
                            id: total_bill_value_label
                            text: 'Rs. 0.00'
                            halign: 'right'
                            bold: True
                            color: 0, 0, 0, 1
                            font_size: '16sp'
                            
                        Label:
                            id: amount_paid_label
                            text: 'Amount Paid:'
                            halign: 'right'
                            bold: True
                            color: 0, 0, 0, 1
                            font_size: '16sp'
                        Label:
                            id: amount_paid_value_label
                            text: 'Rs. 0.00'
                            halign: 'right'
                            bold: True
                            color: 0.2, 0.7, 0.2, 1  # Green text
                            font_size: '16sp'
                            
                        Label:
                            id: balance_due_label
                            text: 'Balance Due:'
                            halign: 'right'
                            bold: True
                            color: 0, 0, 0, 1
                            font_size: '16sp'
                        Label:
                            id: balance_due_value_label
                            text: 'Rs. 0.00'
                            halign: 'right'
                            bold: True
                            color: 0.8, 0.2, 0.2, 1  # Red text
                            font_size: '16sp'
                            
                        # Advance amount (if any)
                        Label:
                            id: advance_label
                            text: 'Advance:'
                            halign: 'right'
                            bold: True
                            color: 0, 0, 0, 1
                            font_size: '16sp'
                        Label:
                            id: advance_value_label
                            text: 'Rs. 0.00'
                            halign: 'right'
                            bold: True
                            color: 0.2, 0.7, 0.2, 1  # Green text
                            font_size: '16sp'

                        # Remaining payment to collect
                        Label:
                            id: remaining_label
                            text: 'Remaining:'
                            halign: 'right'
                            bold: True
                            color: 0, 0, 0, 1
                            font_size: '16sp'
                        Label:
                            id: remaining_value_label
                            text: 'Rs. 0.00'
                            halign: 'right'
                            bold: True
                            color: 0.8, 0.2, 0.2, 1
                            font_size: '16sp'

                        # Pay Now card (shows only on accounts with remaining balance)
                        BoxLayout:
                            cols: 2
                            size_hint_y: None
                            height: '56dp'
                            spacing: 8
                            # Left: small info
                            BoxLayout:
                                orientation: 'vertical'
                                size_hint_x: 0.7
                                Label:
                                    id: current_balance_label
                                    text: 'Current Balance:'
                                    halign: 'left'
                                    color: 0,0,0,1
                                Label:
                                    id: total_paid_label
                                    text: 'Total Paid:'
                                    halign: 'left'
                                    color: 0,0,0,1
                            # Right: Pay Now button
                            BoxLayout:
                                orientation: 'vertical'
                                size_hint_x: 0.3
                                padding: [0,6]
                                Button:
                                    id: pay_now_btn
                                    text: 'Pay Now'
                                    size_hint_y: None
                                    height: '44dp'
                                    background_color: 0.2, 0.7, 0.2, 1
                                    color: 1,1,1,1
                                    on_release: root.open_pay_now_modal()
                
                # AI Payment Date Suggestion
                BoxLayout:
                    orientation: 'vertical'
                    size_hint_y: None
                    height: 80
                    padding: 15
                    spacing: 10
                    canvas.before:
                        Color:
                            rgba: 0.95, 0.98, 1, 1  # Very light blue background
                        Rectangle:
                            pos: self.pos
                            size: self.size
                        Color:
                            rgba: 0.7, 0.85, 1, 0.7  # Light blue border
                        Line:
                            width: 1.5
                            rectangle: (self.x, self.y, self.width, self.height)
                    
                    Label:
                        id: ai_payment_date_label
                        text: 'AI Suggested Payment Date: Not available'
                        size_hint_y: None
                        height: 40
                        color: 0.2, 0.4, 0.8, 1  # Blue text
                        italic: True
                        font_size: '16sp'
                        halign: 'center'
                        valign: 'middle'
                
                # Payment History Section
                BoxLayout:
                    orientation: 'vertical'
                    size_hint_y: None
                    height: 300
                    padding: 15
                    spacing: 10
                    canvas.before:
                        Color:
                            rgba: 1, 1, 1, 1  # White background
                        Rectangle:
                            pos: self.pos
                            size: self.size
                        Color:
                            rgba: 0.9, 0.9, 0.9, 0.5  # Light border
                        Line:
                            width: 1.5
                            rectangle: (self.x, self.y, self.width, self.height)
                    
                    BoxLayout:
                        size_hint_y: None
                        height: 50
                        canvas.before:
                            Color:
                                rgba: 0.2, 0.6, 0.9, 0.2  # Light blue background
                            Rectangle:
                                pos: self.pos
                                size: self.size
                        Label:
                            id: payment_history_label
                            text: 'Payment History'
                            font_size: '18sp'
                            bold: True
                            size_hint_x: 0.7
                            color: 0.2, 0.6, 0.9, 1  # Blue text
                            halign: 'center'
                            valign: 'middle'
                        Button:
                            text: 'Pay'
                            size_hint_x: 0.3
                            background_color: 0.2, 0.7, 0.2, 1
                            color: 1, 1, 1, 1
                            font_size: '16sp'
                            on_release: root.open_pay_now_modal()
                    
                    ScrollView:
                        size_hint_y: None
                        height: 220
                        GridLayout:
                            id: payment_history_list
                            cols: 1
                            size_hint_y: None
                            height: self.minimum_height
                            row_default_height: 60
                            spacing: 8
                            padding: 5
                
                # (Add Payment section removed; payments are handled via Pay Now inline modal in this screen)
                
                # Back Button
                BoxLayout:
                    size_hint_y: None
                    height: 60
                    padding: [0, 10, 0, 0]
                    Button:
                        id: back_to_accounts_btn
                        text: 'Back to Accounts'
                        size_hint_x: 0.5
                        pos_hint: {'center_x': 0.45}
                        background_color: 0.2, 0.6, 0.9, 1  # Blue background
                        color: 1, 1, 1, 1  # White text
                        bold: True
                        font_size: '18sp'
                        on_release: root.go_back()
                    Button:
                        id: delete_account_btn
                        text: 'Delete Account'
                        size_hint_x: 0.5
                        pos_hint: {'center_x': 0.55}
                        background_color: 0.8, 0.2, 0.2, 1  # Red background
                        color: 1, 1, 1, 1
                        bold: True
                        font_size: '18sp'
                        on_release: root.delete_current_account()
'''

if __name__ == '__main__':
    try:
        # Import Builder here to avoid circular import
        from kivy.lang import Builder
        
        # Load the KV language string
        Builder.load_string(KV_LANG)
        
        # Run the app
        BillingApp().run()
    except Exception as e:
        logger.exception("Error occurred while running the application")
        sys.exit(1)

class AccountManagerScreen(Screen):
    """Account manager screen with smooth animations"""
    
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        Clock.schedule_once(self.load_accounts, 0.1)
    
    def load_accounts(self, dt):
        """Load accounts with staggered animation"""
        try:
            accounts = core.load_json('accounts.json')
            self.display_accounts(accounts)
        except Exception as e:
            logger.error(f"Load accounts error: {e}")
    
    def display_accounts(self, accounts):
        """Display accounts with staggered animations"""
        try:
            grid = self.ids.accounts_grid
            grid.clear_widgets()
            
            for i, account in enumerate(accounts):
                account_widget = self.create_account_widget(account)
                account_widget.opacity = 0
                grid.add_widget(account_widget)
                
                # Staggered animation
                Clock.schedule_once(
                    lambda dt, widget=account_widget: Animation(opacity=1, duration=0.3).start(widget),
                    i * 0.1
                )
        except Exception as e:
            logger.error(f"Display accounts error: {e}")
    
    def create_account_widget(self, account):
        """Create animated account widget"""
        try:
            layout = BoxLayout(
                orientation='horizontal',
                size_hint_y=None,
                height=dp(80),
                spacing=dp(15),
                padding=dp(15)
            )
            
            # Add background
            with layout.canvas.before:
                Color(1, 1, 1, 1)
                layout.bg_rect = RoundedRectangle(pos=layout.pos, size=layout.size, radius=[dp(10)])
            
            layout.bind(pos=self.update_bg, size=self.update_bg)
            
            # Account info
            info_layout = BoxLayout(orientation='vertical', size_hint_x=0.6)
            
            name_label = Label(
                text=account.get('name', 'Unknown'),
                color=(0.2, 0.2, 0.2, 1),
                font_size=dp(16),
                bold=True,
                halign='left',
                size_hint_y=0.6
            )
            name_label.bind(size=name_label.setter('text_size'))
            
            balance_text = f"Balance: ₹{account.get('balance', 0):.2f}"
            balance_label = Label(
                text=balance_text,
                color=(0.9, 0.3, 0.3, 1) if account.get('balance', 0) > 0 else (0.3, 0.7, 0.4, 1),
                font_size=dp(14),
                halign='left',
                size_hint_y=0.4
            )
            balance_label.bind(size=balance_label.setter('text_size'))
            
            info_layout.add_widget(name_label)
            info_layout.add_widget(balance_label)
            
            # Action buttons
            btn_layout = BoxLayout(orientation='horizontal', size_hint_x=0.4, spacing=dp(5))
            
            pay_btn = Button(
                text='💳 Pay',
                background_color=(0.3, 0.7, 0.4, 1),
                size_hint_x=0.5
            )
            
            view_btn = Button(
                text='👁️ View',
                background_color=(0.2, 0.4, 0.8, 1),
                size_hint_x=0.5
            )
            
            btn_layout.add_widget(pay_btn)
            btn_layout.add_widget(view_btn)
            
            layout.add_widget(info_layout)
            layout.add_widget(btn_layout)
            
            return layout
            
        except Exception as e:
            logger.error(f"Create account widget error: {e}")
            return BoxLayout()
    
    def update_bg(self, instance, value):
        """Update background rectangle"""
        try:
            instance.bg_rect.pos = instance.pos
            instance.bg_rect.size = instance.size
        except:
            pass
    
    def filter_accounts(self):
        """Filter accounts based on search"""
        try:
            search_text = self.ids.search_input.text.lower()
            accounts = core.load_json('accounts.json')
            
            if search_text:
                filtered = [acc for acc in accounts if search_text in acc.get('name', '').lower()]
            else:
                filtered = accounts
            
            self.display_accounts(filtered)
        except Exception as e:
            logger.error(f"Filter accounts error: {e}")
    
    def show_new_account_dialog(self):
        """Show new account creation dialog"""
        try:
            # Implementation for new account dialog
            pass
        except Exception as e:
            logger.error(f"New account dialog error: {e}")
    
    def export_accounts(self):
        """Export accounts to Excel"""
        try:
            # Implementation for export
            pass
        except Exception as e:
            logger.error(f"Export accounts error: {e}")


class TransactionScreen(Screen):
    """Transaction history screen with smooth animations"""
    
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        Clock.schedule_once(self.load_transactions, 0.1)
    
    def load_transactions(self, dt):
        """Load transactions with animations"""
        try:
            transactions = core.load_json('transactions.json')
            self.display_transactions(transactions)
        except Exception as e:
            logger.error(f"Load transactions error: {e}")
    
    def display_transactions(self, transactions):
        """Display transactions with staggered animations"""
        try:
            grid = self.ids.transactions_grid
            grid.clear_widgets()
            
            for i, transaction in enumerate(transactions[-20:]):  # Show last 20
                tx_widget = self.create_transaction_widget(transaction)
                tx_widget.opacity = 0
                grid.add_widget(tx_widget)
                
                # Staggered animation
                Clock.schedule_once(
                    lambda dt, widget=tx_widget: Animation(opacity=1, duration=0.3).start(widget),
                    i * 0.05
                )
        except Exception as e:
            logger.error(f"Display transactions error: {e}")
    
    def create_transaction_widget(self, transaction):
        """Create animated transaction widget"""
        try:
            layout = BoxLayout(
                orientation='horizontal',
                size_hint_y=None,
                height=dp(70),
                spacing=dp(10),
                padding=dp(15)
            )
            
            # Add background with status color
            status = transaction.get('status', 'Pending')
            if 'Completed' in status:
                bg_color = (0.9, 1.0, 0.9, 1)
            elif 'Paid' in status:
                bg_color = (1.0, 1.0, 0.9, 1)
            else:
                bg_color = (1.0, 0.95, 0.95, 1)
            
            with layout.canvas.before:
                Color(*bg_color)
                layout.bg_rect = RoundedRectangle(pos=layout.pos, size=layout.size, radius=[dp(8)])
            
            layout.bind(pos=self.update_bg, size=self.update_bg)
            
            # Transaction info
            info_layout = BoxLayout(orientation='vertical', size_hint_x=0.7)
            
            # Customer and bill info
            customer_text = f"{transaction.get('party_name', 'Unknown')} - Bill #{transaction.get('bill_no', 'N/A')}"
            customer_label = Label(
                text=customer_text,
                color=(0.2, 0.2, 0.2, 1),
                font_size=dp(14),
                bold=True,
                halign='left',
                size_hint_y=0.5
            )
            customer_label.bind(size=customer_label.setter('text_size'))
            
            # Amount and date
            amount_text = f"₹{transaction.get('net_total', 0):.2f} - {transaction.get('date', 'Unknown')}"
            amount_label = Label(
                text=amount_text,
                color=(0.5, 0.5, 0.5, 1),
                font_size=dp(12),
                halign='left',
                size_hint_y=0.5
            )
            amount_label.bind(size=amount_label.setter('text_size'))
            
            info_layout.add_widget(customer_label)
            info_layout.add_widget(amount_label)
            
            # Status
            status_label = Label(
                text=status,
                color=(0.3, 0.7, 0.4, 1) if 'Completed' in status else (0.9, 0.6, 0.2, 1),
                font_size=dp(12),
                bold=True,
                size_hint_x=0.3
            )
            
            layout.add_widget(info_layout)
            layout.add_widget(status_label)
            
            return layout
            
        except Exception as e:
            logger.error(f"Create transaction widget error: {e}")
            return BoxLayout()
    
    def update_bg(self, instance, value):
        """Update background rectangle"""
        try:
            instance.bg_rect.pos = instance.pos
            instance.bg_rect.size = instance.size
        except:
            pass


class BillingApp(App):
    """Main application class with beautiful UI and animations"""
    
    def build(self):
        """Build the application with modern UI"""
        try:
            # Load KV files
            Builder.load_file('ui_styles.kv')
            Builder.load_file('main_ui.kv')
            
            # Create screen manager with smooth transitions
            self.sm = ScreenManager(transition=SlideTransition(duration=0.3))
            
            # Add screens
            self.billing_screen = BillingScreen(name='billing')
            self.account_screen = AccountManagerScreen(name='account_manager')
            self.transaction_screen = TransactionScreen(name='transactions')
            
            self.sm.add_widget(self.billing_screen)
            self.sm.add_widget(self.account_screen)
            self.sm.add_widget(self.transaction_screen)
            
            # Set initial screen
            self.sm.current = 'billing'
            
            return self.sm
            
        except Exception as e:
            logger.error(f"Build app error: {e}")
            # Fallback to simple layout
            return Label(text="Error loading UI. Please check the installation.")
    
    def on_start(self):
        """Called when app starts"""
        try:
            # Setup window properties
            Window.bind(on_request_close=self.on_request_close)
            
            # Show welcome animation
            self.show_welcome_animation()
            
        except Exception as e:
            logger.error(f"App start error: {e}")
    
    def show_welcome_animation(self):
        """Show welcome animation"""
        try:
            # Create welcome overlay
            overlay = BoxLayout(
                orientation='vertical',
                size_hint=(1, 1),
                pos=(0, 0)
            )
            
            with overlay.canvas.before:
                Color(0.2, 0.4, 0.8, 0.9)
                overlay.bg_rect = Rectangle(pos=overlay.pos, size=overlay.size)
            
            # Welcome text
            welcome_label = Label(
                text='Professional Billing System',
                color=(1, 1, 1, 1),
                font_size=dp(32),
                bold=True
            )
            
            subtitle_label = Label(
                text='Beautiful • Fast • Professional',
                color=(1, 1, 1, 0.8),
                font_size=dp(18)
            )
            
            overlay.add_widget(Label())  # Spacer
            overlay.add_widget(welcome_label)
            overlay.add_widget(subtitle_label)
            overlay.add_widget(Label())  # Spacer
            
            # Add to window
            Window.add_widget(overlay)
            
            # Animate out after 2 seconds
            def remove_overlay(dt):
                anim = Animation(opacity=0, duration=0.5)
                anim.bind(on_complete=lambda *args: Window.remove_widget(overlay))
                anim.start(overlay)
            
            Clock.schedule_once(remove_overlay, 2.0)
            
        except Exception as e:
            logger.error(f"Welcome animation error: {e}")
    
    def show_settings(self):
        """Show settings dialog"""
        try:
            # Implementation for settings
            pass
        except Exception as e:
            logger.error(f"Settings error: {e}")
    
    def show_analytics(self):
        """Show analytics screen"""
        try:
            # Implementation for analytics
            pass
        except Exception as e:
            logger.error(f"Analytics error: {e}")
    
    def show_account_manager(self):
        """Navigate to account manager"""
        try:
            self.sm.transition = SlideTransition(direction='left')
            self.sm.current = 'account_manager'
        except Exception as e:
            logger.error(f"Account manager error: {e}")
    
    def show_transactions(self):
        """Navigate to transactions"""
        try:
            self.sm.transition = SlideTransition(direction='up')
            self.sm.current = 'transactions'
        except Exception as e:
            logger.error(f"Transactions error: {e}")
    
    def show_payment_dialog(self):
        """Show payment dialog"""
        try:
            # Implementation for payment dialog
            pass
        except Exception as e:
            logger.error(f"Payment dialog error: {e}")
    
    def go_back(self):
        """Navigate back to main screen"""
        try:
            self.sm.transition = SlideTransition(direction='right')
            self.sm.current = 'billing'
        except Exception as e:
            logger.error(f"Go back error: {e}")
    
    def confirm_exit(self):
        """Show exit confirmation"""
        try:
            if hasattr(self, 'billing_screen'):
                self.billing_screen.show_confirmation_popup(
                    "Exit Application",
                    "Are you sure you want to exit?",
                    self.stop
                )
        except Exception as e:
            logger.error(f"Confirm exit error: {e}")
    
    def on_request_close(self, *args):
        """Handle window close request"""
        self.confirm_exit()
        return True


def main():
    """Main entry point"""
    try:
        # Initialize AI assistant
        global ai_assistant
        ai_assistant = AIBillingAssistant()
        
        # Run the app
        app = BillingApp()
        app.run()
        
    except Exception as e:
        logger.error(f"Main error: {e}")
        print(f"Error starting application: {e}")


if __name__ == '__main__':
    main()