#!/usr/bin/env python3
"""
IT3040 - ITPM Assignment 1: Transliteration Accuracy Testing
Main Playwright Automation Script
Registration Number: IT23220492

This script automates testing of the chat-style Singlish to Sinhala transliteration
system at https://www.pixelssuite.com/chat-translator

Requirements:
- Python 3.7+
- Playwright >= 1.40.0
- openpyxl >= 3.1.0
"""

import asyncio
import sys
import time
import argparse
from pathlib import Path
from typing import Optional, Dict, Any

try:
    from playwright.async_api import async_playwright, Browser, BrowserContext, Page
    import openpyxl
    from openpyxl import load_workbook
except ImportError as e:
    print(f"Missing required package: {e}")
    print("Please install with: pip install playwright openpyxl")
    sys.exit(1)

class TransliterationTester:
    """Main class for testing Singlish to Sinhala transliteration"""
    
    def __init__(self, excel_path: str, url: str = "https://www.pixelssuite.com/chat-translator"):
        self.excel_path = Path(excel_path)
        self.url = url
        self.browser: Optional[Browser] = None
        self.context: Optional[BrowserContext] = None
        self.page: Optional[Page] = None
        self.workbook = None
        self.worksheet = None
        
    async def setup_browser(self, headless: bool = True):
        """Initialize Playwright browser"""
        self.playwright = await async_playwright().start()
        self.browser = await self.playwright.chromium.launch(headless=headless)
        self.context = await self.browser.new_context()
        self.page = await self.context.new_page()
        
    async def cleanup(self):
        """Clean up browser resources"""
        if self.page:
            await self.page.close()
        if self.context:
            await self.context.close()
        if self.browser:
            await self.browser.close()
        if hasattr(self, 'playwright'):
            await self.playwright.stop()
    
    def load_excel(self):
        """Load and prepare Excel file"""
        if not self.excel_path.exists():
            raise FileNotFoundError(f"Excel file not found: {self.excel_path}")
        
        self.workbook = load_workbook(self.excel_path)
        self.worksheet = self.workbook.active
        print(f"Loaded Excel file: {self.excel_path}")
        
    def find_headers(self) -> Dict[str, int]:
        """Find column headers and return their indices"""
        headers = {}
        header_row = 1
        
        for col in range(1, self.worksheet.max_column + 1):
            cell_value = self.worksheet.cell(row=header_row, column=col).value
            if cell_value:
                cell_value = str(cell_value).strip().lower()
                if "tc id" in cell_value:
                    headers["tc_id"] = col
                elif "input" in cell_value and "length" not in cell_value:
                    headers["input"] = col
                elif "expected" in cell_value:
                    headers["expected"] = col
                elif "actual" in cell_value:
                    headers["actual"] = col
                elif "status" in cell_value:
                    headers["status"] = col
        
        required_headers = ["tc_id", "input", "expected", "actual", "status"]
        for header in required_headers:
            if header not in headers:
                raise ValueError(f"Required header not found: {header}")
        
        print(f"Found headers: {headers}")
        return headers
    
    async def navigate_to_site(self):
        """Navigate to the transliteration website"""
        print(f"Navigating to: {self.url}")
        await self.page.goto(self.url, wait_until="networkidle")
        await self.page.wait_for_timeout(2000)
        
    async def dismiss_overlays(self):
        """Dismiss any overlay popups or modals"""
        try:
            # Look for common overlay selectors
            overlay_selectors = [
                ".modal", ".popup", ".overlay", ".cookie-banner",
                "[role='dialog']", ".notification"
            ]
            
            for selector in overlay_selectors:
                try:
                    elements = await self.page.query_selector_all(selector)
                    for element in elements:
                        if await element.is_visible():
                            await element.click()
                            print(f"Dismissed overlay: {selector}")
                            await self.page.wait_for_timeout(500)
                except:
                    continue
        except Exception as e:
            print(f"Error dismissing overlays: {e}")
    
    async def find_input_output_elements(self):
        """Find input and output elements on the page"""
        try:
            # Try different selectors for input field
            input_selectors = [
                "textarea[placeholder*='type']", 
                "textarea[placeholder*='Singlish']",
                "textarea[placeholder*='chat']",
                "textarea",
                "input[type='text']",
                "[contenteditable='true']"
            ]
            
            input_element = None
            for selector in input_selectors:
                try:
                    element = await self.page.wait_for_selector(selector, timeout=5000)
                    if element and await element.is_visible():
                        input_element = element
                        print(f"Found input element: {selector}")
                        break
                except:
                    continue
            
            if not input_element:
                raise Exception("Could not find input element")
            
            # Try different selectors for output field
            output_selectors = [
                "textarea[readonly]",
                "textarea[disabled]",
                ".output-textarea",
                ".sinhala-output",
                ".result-textarea",
                "textarea:not([placeholder])"
            ]
            
            output_element = None
            for selector in output_selectors:
                try:
                    elements = await self.page.query_selector_all(selector)
                    for element in elements:
                        if await element.is_visible() and element != input_element:
                            output_element = element
                            print(f"Found output element: {selector}")
                            break
                    if output_element:
                        break
                except:
                    continue
            
            if not output_element:
                print("Could not find distinct output element, using first textarea")
                elements = await self.page.query_selector_all("textarea")
                if len(elements) > 1:
                    output_element = elements[1]
                else:
                    output_element = input_element
            
            return input_element, output_element
            
        except Exception as e:
            print(f"Error finding elements: {e}")
            raise
    
    async def clear_textarea(self, element):
        """Clear all text from a textarea element"""
        try:
            await element.click()
            await self.page.keyboard.press("Control+a")
            await self.page.keyboard.press("Delete")
            await self.page.wait_for_timeout(500)
        except Exception as e:
            print(f"Error clearing textarea: {e}")
    
    async def test_transliteration(self, input_element, output_element, text: str, delay: float = 1.0) -> str:
        """Test transliteration of given text"""
        try:
            # Clear input
            await self.clear_textarea(input_element)
            
            # Type the text
            await input_element.type(text, delay=50)
            await self.page.wait_for_timeout(int(delay * 1000))
            
            # Get output text
            if output_element:
                output_text = await output_element.input_value()
                if not output_text:
                    output_text = await output_element.inner_text()
            else:
                output_text = ""
            
            return output_text.strip()
            
        except Exception as e:
            print(f"Error testing transliteration: {e}")
            return ""
    
    def determine_status(self, expected: str, actual: str) -> str:
        """Determine test status based on expected vs actual output"""
        if not expected or not actual:
            return "Fail"
        
        # Clean up both strings for comparison
        expected_clean = expected.strip().lower()
        actual_clean = actual.strip().lower()
        
        # Check if they match exactly
        if expected_clean == actual_clean:
            return "Pass"
        else:
            return "Fail"
    
    async def run_tests(self, start_row: int = 2, end_row: Optional[int] = None, 
                       delay: float = 1.0, headless: bool = True):
        """Run all tests in the Excel file"""
        try:
            # Setup
            self.load_excel()
            headers = self.find_headers()
            await self.setup_browser(headless=headless)
            await self.navigate_to_site()
            await self.dismiss_overlays()
            
            input_element, output_element = await self.find_input_output_elements()
            
            # Determine row range
            if end_row is None:
                end_row = self.worksheet.max_row
            
            print(f"Running tests from row {start_row} to {end_row}")
            
            # Run tests
            tests_run = 0
            tests_passed = 0
            tests_failed = 0
            
            for row in range(start_row, end_row + 1):
                try:
                    # Get test case data
                    tc_id = self.worksheet.cell(row=row, column=headers["tc_id"]).value
                    input_text = self.worksheet.cell(row=row, column=headers["input"]).value
                    expected_output = self.worksheet.cell(row=row, column=headers["expected"]).value
                    
                    if not tc_id:
                        continue
                    
                    print(f"\nTesting {tc_id}: {input_text}")
                    
                    # Run test
                    actual_output = await self.test_transliteration(
                        input_element, output_element, input_text, delay
                    )
                    
                    # Determine status
                    status = self.determine_status(expected_output, actual_output)
                    
                    # Update Excel
                    self.worksheet.cell(row=row, column=headers["actual"], value=actual_output)
                    self.worksheet.cell(row=row, column=headers["status"], value=status)
                    
                    tests_run += 1
                    if status == "Pass":
                        tests_passed += 1
                    else:
                        tests_failed += 1
                    
                    print(f"Status: {status}")
                    print(f"Expected: {expected_output}")
                    print(f"Actual: {actual_output}")
                    
                except Exception as e:
                    print(f"Error testing row {row}: {e}")
                    self.worksheet.cell(row=row, column=headers["status"], value="Error")
                    tests_failed += 1
                    tests_run += 1
            
            # Save results
            self.workbook.save(self.excel_path)
            
            print(f"\nTest Summary:")
            print(f"Total tests run: {tests_run}")
            print(f"Tests passed: {tests_passed}")
            print(f"Tests failed: {tests_failed}")
            print(f"Results saved to: {self.excel_path}")
            
        except Exception as e:
            print(f"Error running tests: {e}")
            raise
        finally:
            await self.cleanup()

async def main():
    """Main function"""
    parser = argparse.ArgumentParser(description="Test Singlish to Sinhala transliteration")
    parser.add_argument("--excel", default="Assignment 1 - Test cases.xlsx", 
                       help="Path to Excel file")
    parser.add_argument("--url", default="https://www.pixelssuite.com/chat-translator",
                       help="URL to test")
    parser.add_argument("--start-row", type=int, default=2,
                       help="Starting row for tests")
    parser.add_argument("--end-row", type=int, help="Ending row for tests")
    parser.add_argument("--delay", type=float, default=1.0,
                       help="Delay in seconds after typing")
    parser.add_argument("--headless", action="store_true", default=True,
                       help="Run browser in headless mode")
    parser.add_argument("--no-headless", dest="headless", action="store_false",
                       help="Run browser in visible mode")
    
    args = parser.parse_args()
    
    tester = TransliterationTester(args.excel, args.url)
    await tester.run_tests(
        start_row=args.start_row,
        end_row=args.end_row,
        delay=args.delay,
        headless=args.headless
    )

if __name__ == "__main__":
    asyncio.run(main())
