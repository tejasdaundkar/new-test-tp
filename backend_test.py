import requests
import sys
import json
from datetime import datetime, timedelta

class TransportBillingAPITester:
    def __init__(self, base_url="https://freightflow-125.preview.emergentagent.com/api"):
        self.base_url = base_url
        self.token = None
        self.tests_run = 0
        self.tests_passed = 0
        self.created_route_id = None
        self.created_vehicle_id = None
        self.created_trip_id = None
        self.bill_number = None

    def run_test(self, name, method, endpoint, expected_status, data=None, params=None):
        """Run a single API test"""
        url = f"{self.base_url}/{endpoint}"
        headers = {'Content-Type': 'application/json'}
        if self.token:
            headers['Authorization'] = f'Bearer {self.token}'

        self.tests_run += 1
        print(f"\n🔍 Testing {name}...")
        print(f"   URL: {url}")
        
        try:
            if method == 'GET':
                response = requests.get(url, headers=headers, params=params)
            elif method == 'POST':
                response = requests.post(url, json=data, headers=headers)
            elif method == 'PUT':
                response = requests.put(url, json=data, headers=headers)
            elif method == 'DELETE':
                response = requests.delete(url, headers=headers)

            success = response.status_code == expected_status
            if success:
                self.tests_passed += 1
                print(f"✅ Passed - Status: {response.status_code}")
                try:
                    return success, response.json()
                except:
                    return success, {}
            else:
                print(f"❌ Failed - Expected {expected_status}, got {response.status_code}")
                try:
                    error_detail = response.json()
                    print(f"   Error: {error_detail}")
                except:
                    print(f"   Response: {response.text}")

            return success, {}

        except Exception as e:
            print(f"❌ Failed - Error: {str(e)}")
            return False, {}

    def test_login(self):
        """Test login and get token"""
        print("\n=== AUTHENTICATION TESTS ===")
        success, response = self.run_test(
            "Admin Login",
            "POST",
            "auth/login",
            200,
            data={"username": "admin", "password": "Admin@123"}
        )
        if success and 'access_token' in response:
            self.token = response['access_token']
            print(f"   Token obtained: {self.token[:20]}...")
            return True
        return False

    def test_dashboard_stats(self):
        """Test dashboard stats"""
        print("\n=== DASHBOARD TESTS ===")
        success, response = self.run_test(
            "Dashboard Stats",
            "GET",
            "dashboard/stats",
            200
        )
        if success:
            print(f"   Stats: {response}")
        return success

    def test_company_settings(self):
        """Test company settings"""
        print("\n=== COMPANY SETTINGS TESTS ===")
        
        # Get current settings
        success, response = self.run_test(
            "Get Company Settings",
            "GET",
            "company-settings",
            200
        )
        
        # Update settings
        company_data = {
            "company_name": "Test Transport Company",
            "company_address": "123 Test Street, Mumbai, Maharashtra 400001",
            "mobile": "9876543210",
            "client_name": "Test Client Ltd",
            "client_address": "456 Client Road, Pune, Maharashtra 411001"
        }
        
        success, response = self.run_test(
            "Update Company Settings",
            "PUT",
            "company-settings",
            200,
            data=company_data
        )
        return success

    def test_routes(self):
        """Test route management"""
        print("\n=== ROUTE MANAGEMENT TESTS ===")
        
        # Get existing routes
        success, response = self.run_test(
            "Get Routes",
            "GET",
            "routes",
            200
        )
        
        # Create Mumbai to Pune route
        route_data = {
            "from_location": "Mumbai",
            "to_location": "Pune"
        }
        
        success, response = self.run_test(
            "Create Mumbai-Pune Route",
            "POST",
            "routes",
            200,
            data=route_data
        )
        
        if success and 'id' in response:
            self.created_route_id = response['id']
            print(f"   Created route ID: {self.created_route_id}")
        
        # Create return route
        return_route_data = {
            "from_location": "Pune",
            "to_location": "Mumbai"
        }
        
        success2, response2 = self.run_test(
            "Create Pune-Mumbai Route",
            "POST",
            "routes",
            200,
            data=return_route_data
        )
        
        return success and success2

    def test_rate_master(self):
        """Test rate master with custom weight slabs"""
        print("\n=== RATE MASTER TESTS ===")
        
        if not self.created_route_id:
            print("❌ No route ID available for rate master test")
            return False
        
        # Get current rate master
        success, response = self.run_test(
            "Get Rate Master",
            "GET",
            f"rate-master/{self.created_route_id}",
            200
        )
        
        # Create rate master with default and custom slabs
        rate_data = {
            "route_id": self.created_route_id,
            "slabs": [
                {"weight": "2 Ton", "single_trip_rate": 2000, "return_trip_rate": 3500},
                {"weight": "5 Ton", "single_trip_rate": 3000, "return_trip_rate": 5500},
                {"weight": "10 Ton", "single_trip_rate": 4000, "return_trip_rate": 7500},
                {"weight": "12 Ton", "single_trip_rate": 5000, "return_trip_rate": 9000},
                {"weight": "15 Ton", "single_trip_rate": 6000, "return_trip_rate": 11000}
            ]
        }
        
        success, response = self.run_test(
            "Update Rate Master with Custom Slabs",
            "PUT",
            "rate-master",
            200,
            data=rate_data
        )
        
        # Test rate calculation for custom weight
        if success:
            calc_data = {
                "from_location": "Mumbai",
                "to_location": "Pune",
                "weight": "12 Ton",
                "trip_type": "Single"
            }
            
            success2, response2 = self.run_test(
                "Calculate Rate for 12 Ton Single",
                "POST",
                "rate-master/calculate",
                200,
                data=calc_data
            )
            
            if success2:
                expected_rate = 5000
                actual_rate = response2.get('rate')
                if actual_rate == expected_rate:
                    print(f"✅ Rate calculation correct: {actual_rate}")
                else:
                    print(f"❌ Rate calculation incorrect: expected {expected_rate}, got {actual_rate}")
                    return False
        
        return success

    def test_vehicles(self):
        """Test vehicle management"""
        print("\n=== VEHICLE MANAGEMENT TESTS ===")
        
        # Get existing vehicles
        success, response = self.run_test(
            "Get Vehicles",
            "GET",
            "vehicles",
            200
        )
        
        # Create vehicles
        vehicle_data = {"vehicle_number": "MH-14-1234"}
        
        success, response = self.run_test(
            "Create Vehicle MH-14-1234",
            "POST",
            "vehicles",
            200,
            data=vehicle_data
        )
        
        if success and 'id' in response:
            self.created_vehicle_id = response['id']
        
        # Create second vehicle
        vehicle_data2 = {"vehicle_number": "MH-14-5678"}
        
        success2, response2 = self.run_test(
            "Create Vehicle MH-14-5678",
            "POST",
            "vehicles",
            200,
            data=vehicle_data2
        )
        
        return success and success2

    def test_trips(self):
        """Test trip management"""
        print("\n=== TRIP MANAGEMENT TESTS ===")
        
        # Get existing trips
        success, response = self.run_test(
            "Get Trips",
            "GET",
            "trips",
            200
        )
        
        # Create a trip
        today = datetime.now().strftime('%Y-%m-%d')
        trip_data = {
            "date": today,
            "from_location": "Mumbai",
            "to_location": "Pune",
            "vehicle": "MH-14-1234",
            "weight": "12 Ton",
            "trip_type": "Single",
            "category": "Regular",
            "challan_number": "CH001",
            "base_rent": 5000,
            "extra_charges": [
                {"description": "Loading Charge", "amount": 500}
            ],
            "final_rent": 5500
        }
        
        success, response = self.run_test(
            "Create Trip",
            "POST",
            "trips",
            200,
            data=trip_data
        )
        
        if success and 'id' in response:
            self.created_trip_id = response['id']
            print(f"   Created trip ID: {self.created_trip_id}")
        
        return success

    def test_invoices(self):
        """Test invoice generation"""
        print("\n=== INVOICE TESTS ===")
        
        # Generate invoice
        today = datetime.now().strftime('%Y-%m-%d')
        invoice_data = {
            "from_date": today,
            "to_date": today,
            "category": "Regular"
        }
        
        success, response = self.run_test(
            "Generate Invoice",
            "POST",
            "invoices/generate",
            200,
            data=invoice_data
        )
        
        if success and 'bill_number' in response:
            self.bill_number = response['bill_number']
            print(f"   Generated bill number: {self.bill_number}")
            
            # Test get invoice
            success2, response2 = self.run_test(
                "Get Invoice",
                "GET",
                f"invoices/{self.bill_number}",
                200
            )
            
            # Test PDF download
            success3, response3 = self.run_test(
                "Download Invoice PDF",
                "GET",
                f"invoices/{self.bill_number}/pdf",
                200
            )
            
            # Test Excel download
            success4, response4 = self.run_test(
                "Download Invoice Excel",
                "GET",
                f"invoices/{self.bill_number}/excel",
                200
            )
            
            return success and success2 and success3 and success4
        
        return success

    def test_user_management(self):
        """Test user management (admin only)"""
        print("\n=== USER MANAGEMENT TESTS ===")
        
        success, response = self.run_test(
            "Get Users",
            "GET",
            "users",
            200
        )
        
        return success

    def run_all_tests(self):
        """Run all tests in sequence"""
        print("🚀 Starting Transport Billing API Tests")
        print(f"Base URL: {self.base_url}")
        
        # Authentication is required for all other tests
        if not self.test_login():
            print("❌ Login failed, stopping all tests")
            return False
        
        # Run all test suites
        test_results = [
            self.test_dashboard_stats(),
            self.test_company_settings(),
            self.test_routes(),
            self.test_rate_master(),
            self.test_vehicles(),
            self.test_trips(),
            self.test_invoices(),
            self.test_user_management()
        ]
        
        # Print final results
        print(f"\n📊 FINAL RESULTS")
        print(f"Tests passed: {self.tests_passed}/{self.tests_run}")
        print(f"Success rate: {(self.tests_passed/self.tests_run)*100:.1f}%")
        
        if all(test_results):
            print("🎉 All test suites passed!")
            return True
        else:
            print("❌ Some tests failed")
            return False

def main():
    tester = TransportBillingAPITester()
    success = tester.run_all_tests()
    return 0 if success else 1

if __name__ == "__main__":
    sys.exit(main())