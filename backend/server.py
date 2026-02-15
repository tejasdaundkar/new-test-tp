from fastapi import FastAPI, APIRouter, HTTPException, Depends, status
from fastapi.security import HTTPBearer, HTTPAuthorizationCredentials
from fastapi.responses import StreamingResponse, HTMLResponse
from dotenv import load_dotenv
from starlette.middleware.cors import CORSMiddleware
from motor.motor_asyncio import AsyncIOMotorClient
import os
import logging
from pathlib import Path
from pydantic import BaseModel, Field, ConfigDict
from typing import List, Optional
from datetime import datetime, timezone, timedelta
from passlib.context import CryptContext
from jose import JWTError, jwt
import io
import zipfile
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
import boto3
from botocore.exceptions import ClientError
from weasyprint import HTML, CSS

# Import shared invoice template
from invoice_template import (
    generate_full_invoice_html,
    get_invoice_data_for_frontend,
    flatten_trips_with_spacing,
    paginate_rows,
    format_date,
    format_amount,
    COLUMN_WIDTHS,
    ROWS_PER_PAGE
)

ROOT_DIR = Path(__file__).parent
load_dotenv(ROOT_DIR / '.env')

# MongoDB connection
mongo_url = os.environ['MONGO_URL']
client = AsyncIOMotorClient(mongo_url)
db = client[os.environ['DB_NAME']]

# S3 Configuration
s3_client = None
S3_BUCKET = os.environ.get('AWS_S3_BUCKET_NAME', '')
if S3_BUCKET and os.environ.get('AWS_ACCESS_KEY_ID') and os.environ.get('AWS_SECRET_ACCESS_KEY'):
    s3_client = boto3.client(
        's3',
        aws_access_key_id=os.environ.get('AWS_ACCESS_KEY_ID'),
        aws_secret_access_key=os.environ.get('AWS_SECRET_ACCESS_KEY'),
        region_name=os.environ.get('AWS_REGION', 'us-east-1')
    )
    logging.info("S3 client initialized successfully")
else:
    logging.warning("S3 credentials not configured. Invoice uploads to S3 will be disabled.")

# Security
pwd_context = CryptContext(schemes=["bcrypt"], deprecated="auto")
security = HTTPBearer()
SECRET_KEY = os.environ.get("JWT_SECRET", "transport-billing-secret-key-change-in-production")
ALGORITHM = "HS256"
ACCESS_TOKEN_EXPIRE_MINUTES = 60 * 24  # 24 hours

app = FastAPI()
api_router = APIRouter(prefix="/api")

# ============ MODELS ============

class UserCreate(BaseModel):
    username: str
    password: str
    role: str = "OPERATOR"

class UserResponse(BaseModel):
    username: str
    role: str

class LoginRequest(BaseModel):
    username: str
    password: str

class LoginResponse(BaseModel):
    access_token: str
    token_type: str
    user: UserResponse

class ChangePasswordRequest(BaseModel):
    old_password: str
    new_password: str

class CompanySettings(BaseModel):
    company_name: str
    company_address: str
    mobile: str
    client_name: str
    client_address: str

class Route(BaseModel):
    from_location: str
    to_location: str

class RouteResponse(BaseModel):
    id: str
    from_location: str
    to_location: str

class WeightSlab(BaseModel):
    weight: str  # "2 Ton", "5 Ton", "10 Ton"
    single_trip_rate: float
    return_trip_rate: float

class RateMaster(BaseModel):
    route_id: str
    slabs: List[WeightSlab]

class RateMasterResponse(BaseModel):
    id: str
    route_id: str
    slabs: List[WeightSlab]

class Vehicle(BaseModel):
    vehicle_number: str

class VehicleResponse(BaseModel):
    id: str
    vehicle_number: str

class ExtraCharge(BaseModel):
    description: str
    amount: float

class TripCreate(BaseModel):
    date: str  # YYYY-MM-DD
    from_location: str
    to_location: str
    vehicle: str
    weight: str
    trip_type: str  # "Single" or "Return"
    category: str  # "Regular", "Dispatch", "Local"
    challan_number: Optional[str] = None
    base_rent: float
    extra_charges: List[ExtraCharge] = []
    final_rent: float

class TripResponse(BaseModel):
    id: str
    date: str
    from_location: str
    to_location: str
    vehicle: str
    weight: str
    trip_type: str
    category: str
    challan_number: Optional[str]
    base_rent: float
    extra_charges: List[ExtraCharge]
    final_rent: float

class InvoiceGenerateRequest(BaseModel):
    from_date: str
    to_date: str
    category: str  # "Regular" or "Local"

class InvoiceResponse(BaseModel):
    bill_number: int
    category: str
    from_date: str
    to_date: str
    total_amount: float
    regular_trips: List[TripResponse]
    dispatch_trips: List[TripResponse]
    created_at: str
    s3_url: Optional[str] = None

class RateCalculateRequest(BaseModel):
    from_location: str
    to_location: str
    weight: str
    trip_type: str

class RateCalculateResponse(BaseModel):
    rate: Optional[float]
    found: bool

# ============ AUTH HELPERS ============

def verify_password(plain_password, hashed_password):
    return pwd_context.verify(plain_password, hashed_password)

def get_password_hash(password):
    return pwd_context.hash(password)

def create_access_token(data: dict):
    to_encode = data.copy()
    expire = datetime.now(timezone.utc) + timedelta(minutes=ACCESS_TOKEN_EXPIRE_MINUTES)
    to_encode.update({"exp": expire})
    encoded_jwt = jwt.encode(to_encode, SECRET_KEY, algorithm=ALGORITHM)
    return encoded_jwt

async def get_current_user(credentials: HTTPAuthorizationCredentials = Depends(security)):
    try:
        token = credentials.credentials
        payload = jwt.decode(token, SECRET_KEY, algorithms=[ALGORITHM])
        username: str = payload.get("sub")
        if username is None:
            raise HTTPException(status_code=401, detail="Invalid authentication credentials")
    except JWTError:
        raise HTTPException(status_code=401, detail="Invalid authentication credentials")
    
    user = await db.users.find_one({"username": username}, {"_id": 0})
    if user is None:
        raise HTTPException(status_code=401, detail="User not found")
    return user

async def get_admin_user(current_user: dict = Depends(get_current_user)):
    if current_user["role"] != "ADMIN":
        raise HTTPException(status_code=403, detail="Admin access required")
    return current_user

# ============ SEED DATA ============

async def seed_default_data():
    # Check if users exist
    admin_exists = await db.users.find_one({"username": "admin"})
    if not admin_exists:
        admin = {
            "username": "admin",
            "password": get_password_hash("Admin@123"),
            "role": "ADMIN"
        }
        await db.users.insert_one(admin)
        logging.info("Default admin user created")
    
    operator_exists = await db.users.find_one({"username": "operator"})
    if not operator_exists:
        operator = {
            "username": "operator",
            "password": get_password_hash("Operator@123"),
            "role": "OPERATOR"
        }
        await db.users.insert_one(operator)
        logging.info("Default operator user created")
    
    # Initialize bill counter
    counter_exists = await db.counters.find_one({"_id": "bill_number"})
    if not counter_exists:
        await db.counters.insert_one({"_id": "bill_number", "sequence_value": 0})
        logging.info("Bill counter initialized")

@app.on_event("startup")
async def startup_event():
    await seed_default_data()

# ============ AUTH ROUTES ============

@api_router.post("/auth/login", response_model=LoginResponse)
async def login(request: LoginRequest):
    user = await db.users.find_one({"username": request.username}, {"_id": 0})
    if not user or not verify_password(request.password, user["password"]):
        raise HTTPException(status_code=401, detail="Incorrect username or password")
    
    access_token = create_access_token(data={"sub": user["username"]})
    return {
        "access_token": access_token,
        "token_type": "bearer",
        "user": {"username": user["username"], "role": user["role"]}
    }

@api_router.get("/auth/me", response_model=UserResponse)
async def get_me(current_user: dict = Depends(get_current_user)):
    return {"username": current_user["username"], "role": current_user["role"]}

@api_router.post("/auth/change-password")
async def change_password(request: ChangePasswordRequest, current_user: dict = Depends(get_current_user)):
    if not verify_password(request.old_password, current_user["password"]):
        raise HTTPException(status_code=400, detail="Incorrect old password")
    
    new_hashed = get_password_hash(request.new_password)
    await db.users.update_one(
        {"username": current_user["username"]},
        {"$set": {"password": new_hashed}}
    )
    return {"message": "Password changed successfully"}

# ============ COMPANY SETTINGS ============

@api_router.get("/company-settings")
async def get_company_settings(current_user: dict = Depends(get_current_user)):
    settings = await db.company_settings.find_one({}, {"_id": 0})
    if not settings:
        return {}
    return settings

@api_router.put("/company-settings")
async def update_company_settings(settings: CompanySettings, current_user: dict = Depends(get_admin_user)):
    await db.company_settings.delete_many({})
    await db.company_settings.insert_one(settings.model_dump())
    return {"message": "Company settings updated successfully"}

# ============ ROUTES ============

@api_router.get("/routes", response_model=List[RouteResponse])
async def get_routes(current_user: dict = Depends(get_current_user)):
    routes = await db.routes.find({}, {"_id": 0}).to_list(1000)
    return [{"id": r["id"], "from_location": r["from_location"], "to_location": r["to_location"]} for r in routes]

@api_router.post("/routes", response_model=RouteResponse)
async def create_route(route: Route, current_user: dict = Depends(get_admin_user)):
    import uuid
    route_id = str(uuid.uuid4())
    doc = {"id": route_id, **route.model_dump()}
    await db.routes.insert_one(doc)
    return {"id": route_id, **route.model_dump()}

@api_router.delete("/routes/{route_id}")
async def delete_route(route_id: str, current_user: dict = Depends(get_admin_user)):
    await db.routes.delete_one({"id": route_id})
    await db.rate_master.delete_one({"route_id": route_id})
    return {"message": "Route deleted successfully"}

# ============ RATE MASTER ============

@api_router.get("/rate-master/{route_id}")
async def get_rate_master(route_id: str, current_user: dict = Depends(get_current_user)):
    rate = await db.rate_master.find_one({"route_id": route_id}, {"_id": 0})
    if not rate:
        return {"route_id": route_id, "slabs": []}
    return rate

@api_router.put("/rate-master")
async def update_rate_master(rate: RateMaster, current_user: dict = Depends(get_admin_user)):
    await db.rate_master.update_one(
        {"route_id": rate.route_id},
        {"$set": rate.model_dump()},
        upsert=True
    )
    return {"message": "Rate master updated successfully"}

@api_router.post("/rate-master/calculate", response_model=RateCalculateResponse)
async def calculate_rate(request: RateCalculateRequest, current_user: dict = Depends(get_current_user)):
    # Find route
    route = await db.routes.find_one({
        "from_location": request.from_location,
        "to_location": request.to_location
    })
    
    if not route:
        return {"rate": None, "found": False}
    
    # Find rate master
    rate_master = await db.rate_master.find_one({"route_id": route["id"]})
    if not rate_master:
        return {"rate": None, "found": False}
    
    # Find matching slab
    for slab in rate_master["slabs"]:
        if slab["weight"] == request.weight:
            rate = slab["single_trip_rate"] if request.trip_type == "Single" else slab["return_trip_rate"]
            return {"rate": rate, "found": True}
    
    return {"rate": None, "found": False}

# ============ VEHICLES ============

@api_router.get("/vehicles", response_model=List[VehicleResponse])
async def get_vehicles(current_user: dict = Depends(get_current_user)):
    vehicles = await db.vehicles.find({}, {"_id": 0}).to_list(1000)
    return vehicles

@api_router.post("/vehicles", response_model=VehicleResponse)
async def create_vehicle(vehicle: Vehicle, current_user: dict = Depends(get_admin_user)):
    import uuid
    vehicle_id = str(uuid.uuid4())
    doc = {"id": vehicle_id, **vehicle.model_dump()}
    await db.vehicles.insert_one(doc)
    return {"id": vehicle_id, **vehicle.model_dump()}

@api_router.delete("/vehicles/{vehicle_id}")
async def delete_vehicle(vehicle_id: str, current_user: dict = Depends(get_admin_user)):
    await db.vehicles.delete_one({"id": vehicle_id})
    return {"message": "Vehicle deleted successfully"}

# ============ TRIPS ============

@api_router.get("/trips", response_model=List[TripResponse])
async def get_trips(
    from_date: str = None,
    to_date: str = None,
    category: str = None,
    current_user: dict = Depends(get_current_user)
):
    """Get trips with optional filters"""
    query = {}
    if from_date and to_date:
        query["date"] = {"$gte": from_date, "$lte": to_date}
    if category:
        query["category"] = category
    
    trips = await db.trips.find(query, {"_id": 0}).sort("date", -1 if not from_date else 1).to_list(1000)
    return trips

@api_router.post("/trips", response_model=TripResponse)
async def create_trip(trip: TripCreate, current_user: dict = Depends(get_current_user)):
    import uuid
    trip_id = str(uuid.uuid4())
    doc = {"id": trip_id, **trip.model_dump()}
    await db.trips.insert_one(doc)
    return {"id": trip_id, **trip.model_dump()}

@api_router.put("/trips/{trip_id}")
async def update_trip(trip_id: str, trip: TripCreate, current_user: dict = Depends(get_current_user)):
    await db.trips.update_one({"id": trip_id}, {"$set": trip.model_dump()})
    return {"id": trip_id, **trip.model_dump()}

@api_router.delete("/trips/{trip_id}")
async def delete_trip(trip_id: str, current_user: dict = Depends(get_current_user)):
    await db.trips.delete_one({"id": trip_id})
    return {"message": "Trip deleted successfully"}

# ============ INVOICES ============

async def get_next_bill_number():
    result = await db.counters.find_one_and_update(
        {"_id": "bill_number"},
        {"$inc": {"sequence_value": 1}},
        return_document=True
    )
    return result["sequence_value"]

def generate_invoice_pdf(invoice, company):
    """Generate PDF invoice using WeasyPrint from shared HTML template"""
    # Generate HTML using shared template
    html_content = generate_full_invoice_html(invoice, company)
    
    # Convert HTML to PDF using WeasyPrint
    buffer = io.BytesIO()
    HTML(string=html_content).write_pdf(buffer)
    buffer.seek(0)
    return buffer

async def upload_to_s3(file_buffer, filename):
    """Upload file to S3 bucket"""
    if not s3_client or not S3_BUCKET:
        logging.warning("S3 not configured, skipping upload")
        return None
    
    try:
        s3_client.upload_fileobj(
            file_buffer,
            S3_BUCKET,
            filename,
            ExtraArgs={'ContentType': 'application/pdf'}
        )
        s3_url = f"https://{S3_BUCKET}.s3.amazonaws.com/{filename}"
        logging.info(f"Invoice uploaded to S3: {s3_url}")
        return s3_url
    except ClientError as e:
        logging.error(f"Failed to upload to S3: {e}")
        return None

@api_router.get("/invoices/next-bill-number")
async def get_next_bill_number_preview(current_user: dict = Depends(get_current_user)):
    """Get next bill number without incrementing counter"""
    counter = await db.counters.find_one({"_id": "bill_number"})
    next_number = (counter.get("sequence_value", 0) + 1) if counter else 1
    return {"next_bill_number": next_number}

@api_router.get("/trips")
async def get_trips_filtered(
    from_date: str = None,
    to_date: str = None,
    category: str = None,
    current_user: dict = Depends(get_current_user)
):
    """Get trips with optional filters"""
    query = {}
    if from_date and to_date:
        query["date"] = {"$gte": from_date, "$lte": to_date}
    if category:
        query["category"] = category
    
    trips = await db.trips.find(query, {"_id": 0}).sort("date", 1).to_list(1000)
    return trips

@api_router.post("/invoices/save-manual")
async def save_manual_invoice(invoice_data: dict, current_user: dict = Depends(get_current_user)):
    """Save invoice with manual bill number"""
    bill_number = invoice_data.get("bill_number")
    
    # Check if bill number already exists
    existing = await db.invoices.find_one({"bill_number": bill_number})
    if existing:
        raise HTTPException(status_code=400, detail="Bill number already exists")
    
    # Update counter if manual number is higher
    counter = await db.counters.find_one({"_id": "bill_number"})
    if counter and bill_number > counter.get("sequence_value", 0):
        await db.counters.update_one(
            {"_id": "bill_number"},
            {"$set": {"sequence_value": bill_number}}
        )
    
    # Generate PDF and upload to S3
    company = await db.company_settings.find_one({}, {"_id": 0})
    if company:
        pdf_buffer = generate_invoice_pdf(invoice_data, company)
        filename = f"invoices/invoice_{bill_number}_{datetime.now().strftime('%Y%m%d')}.pdf"
        s3_url = await upload_to_s3(pdf_buffer, filename)
        if s3_url:
            invoice_data["s3_url"] = s3_url
    
    # Save invoice
    await db.invoices.insert_one(invoice_data)
    
    return {"message": "Invoice saved successfully", "bill_number": bill_number}

@api_router.post("/invoices/generate", response_model=InvoiceResponse)
async def generate_invoice(request: InvoiceGenerateRequest, current_user: dict = Depends(get_current_user)):
    # Fetch regular trips
    regular_trips = await db.trips.find({
        "date": {"$gte": request.from_date, "$lte": request.to_date},
        "category": "Regular"
    }, {"_id": 0}).sort("date", 1).to_list(1000)
    
    # Fetch dispatch trips
    dispatch_trips = await db.trips.find({
        "date": {"$gte": request.from_date, "$lte": request.to_date},
        "category": "Dispatch"
    }, {"_id": 0}).sort("date", 1).to_list(1000)
    
    if request.category == "Local":
        regular_trips = await db.trips.find({
            "date": {"$gte": request.from_date, "$lte": request.to_date},
            "category": "Local"
        }, {"_id": 0}).sort("date", 1).to_list(1000)
        dispatch_trips = []
    
    all_trips = regular_trips + dispatch_trips
    if not all_trips:
        raise HTTPException(status_code=400, detail="No trips found for the selected date range")
    
    total_amount = sum(t["final_rent"] for t in all_trips)
    bill_number = await get_next_bill_number()
    
    invoice = {
        "bill_number": bill_number,
        "category": request.category,
        "from_date": request.from_date,
        "to_date": request.to_date,
        "total_amount": total_amount,
        "regular_trips": regular_trips,
        "dispatch_trips": dispatch_trips,
        "created_at": datetime.now(timezone.utc).isoformat(),
        "s3_url": None
    }
    
    # Generate PDF and upload to S3
    company = await db.company_settings.find_one({}, {"_id": 0})
    if company:
        pdf_buffer = generate_invoice_pdf(invoice, company)
        filename = f"invoices/invoice_{bill_number}_{datetime.now().strftime('%Y%m%d')}.pdf"
        s3_url = await upload_to_s3(pdf_buffer, filename)
        if s3_url:
            invoice["s3_url"] = s3_url
    
    await db.invoices.insert_one(invoice)
    
    return invoice

@api_router.get("/invoices/{bill_number}")
async def get_invoice(bill_number: int, current_user: dict = Depends(get_current_user)):
    invoice = await db.invoices.find_one({"bill_number": bill_number}, {"_id": 0})
    if not invoice:
        raise HTTPException(status_code=404, detail="Invoice not found")
    return invoice

@api_router.get("/invoices")
async def get_all_invoices(current_user: dict = Depends(get_current_user)):
    invoices = await db.invoices.find({}, {"_id": 0}).sort("bill_number", -1).to_list(100)
    return invoices

# ============ EXCEL EXPORT (Synced with HTML Template) ============

def create_excel_page(invoice, company, rows, page_num, total_pages, is_total_page=False, grand_total=0):
    """Create a single Excel page that matches the HTML/PDF layout exactly"""
    wb = Workbook()
    ws = wb.active
    ws.title = f"Page {page_num}"
    
    bill_number = invoice.get('bill_number', '')
    bill_date = invoice.get('bill_date', datetime.now().strftime('%Y-%m-%d'))
    
    # Styles
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    thick_border = Border(
        left=Side(style='medium'),
        right=Side(style='medium'),
        top=Side(style='medium'),
        bottom=Side(style='medium')
    )
    header_fill = PatternFill(start_color='E2E8F0', end_color='E2E8F0', fill_type='solid')
    
    # Column widths (synced with HTML template)
    # Convert mm to Excel column width (approximate: 1 character ≈ 2.14mm)
    ws.column_dimensions['A'].width = 8.4   # Date: 18mm
    ws.column_dimensions['B'].width = 32    # Description: 68mm
    ws.column_dimensions['C'].width = 13    # Vehicle: 28mm
    ws.column_dimensions['D'].width = 10    # Challan: 22mm
    ws.column_dimensions['E'].width = 10    # Amount: 22mm
    ws.column_dimensions['F'].width = 10    # Weight: 22mm
    
    row = 1
    
    # === HEADER SECTION ===
    # Company name
    ws.merge_cells(f'A{row}:F{row}')
    ws[f'A{row}'] = company.get('company_name', '')
    ws[f'A{row}'].font = Font(bold=True, size=14)
    ws[f'A{row}'].alignment = Alignment(horizontal='center')
    row += 1
    
    # Company address
    ws.merge_cells(f'A{row}:F{row}')
    ws[f'A{row}'] = company.get('company_address', '')
    ws[f'A{row}'].font = Font(size=8)
    ws[f'A{row}'].alignment = Alignment(horizontal='center')
    row += 1
    
    # Mobile
    ws[f'F{row}'] = f"Mobile: {company.get('mobile', '')}"
    ws[f'F{row}'].font = Font(size=8)
    ws[f'F{row}'].alignment = Alignment(horizontal='right')
    row += 1
    
    # Empty row
    row += 1
    
    # Client and Bill info row
    ws.merge_cells(f'A{row}:D{row}')
    ws[f'A{row}'] = f"TO, {company.get('client_name', '')}"
    ws[f'A{row}'].font = Font(bold=True, size=9)
    ws[f'A{row}'].border = thin_border
    
    ws[f'E{row}'] = f"No. {bill_number}"
    ws[f'E{row}'].font = Font(bold=True, size=9)
    ws[f'E{row}'].alignment = Alignment(horizontal='right')
    ws[f'E{row}'].border = thin_border
    ws[f'F{row}'].border = thin_border
    row += 1
    
    ws.merge_cells(f'A{row}:D{row}')
    ws[f'A{row}'] = company.get('client_address', '')
    ws[f'A{row}'].font = Font(size=8)
    ws[f'A{row}'].border = thin_border
    
    ws[f'E{row}'] = f"Date: {format_date(bill_date)}"
    ws[f'E{row}'].font = Font(size=8)
    ws[f'E{row}'].alignment = Alignment(horizontal='right')
    ws[f'E{row}'].border = thin_border
    ws[f'F{row}'].border = thin_border
    row += 1
    
    # Empty row
    row += 1
    
    # === TABLE HEADER ===
    headers = ['Date', 'Description', 'Vehicle No', 'Ch.No', 'Amount', 'Weight']
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=row, column=col_idx, value=header)
        cell.font = Font(bold=True, size=8)
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center' if col_idx != 5 else 'right')
    row += 1
    
    # === TABLE BODY ===
    if is_total_page:
        # Total row only
        ws.merge_cells(f'A{row}:D{row}')
        ws[f'A{row}'] = 'TOTAL'
        ws[f'A{row}'].font = Font(bold=True, size=9)
        ws[f'A{row}'].alignment = Alignment(horizontal='right')
        ws[f'A{row}'].fill = header_fill
        ws[f'A{row}'].border = thin_border
        
        ws[f'E{row}'] = int(grand_total)
        ws[f'E{row}'].font = Font(bold=True, size=9)
        ws[f'E{row}'].alignment = Alignment(horizontal='right')
        ws[f'E{row}'].fill = header_fill
        ws[f'E{row}'].border = thin_border
        
        ws[f'F{row}'] = ''
        ws[f'F{row}'].fill = header_fill
        ws[f'F{row}'].border = thin_border
        row += 1
    else:
        # Regular trip rows
        for item in rows:
            if item['type'] == 'trip':
                trip = item['data']
                desc = f"{trip.get('from_location', '')} TO {trip.get('to_location', '')}"
                
                ws.cell(row=row, column=1, value=format_date(trip.get('date', ''))).border = thin_border
                ws.cell(row=row, column=1).font = Font(size=8)
                
                cell = ws.cell(row=row, column=2, value=desc)
                cell.border = thin_border
                cell.font = Font(size=8)
                cell.alignment = Alignment(wrap_text=True)
                
                ws.cell(row=row, column=3, value=trip.get('vehicle', '')).border = thin_border
                ws.cell(row=row, column=3).font = Font(size=8)
                
                cell = ws.cell(row=row, column=4, value=trip.get('challan_number', '') or '')
                cell.border = thin_border
                cell.font = Font(size=8)
                cell.alignment = Alignment(wrap_text=True)
                
                cell = ws.cell(row=row, column=5, value=int(trip.get('base_rent', 0)))
                cell.border = thin_border
                cell.font = Font(size=8)
                cell.alignment = Alignment(horizontal='right')
                
                ws.cell(row=row, column=6, value=trip.get('weight', '')).border = thin_border
                ws.cell(row=row, column=6).font = Font(size=8)
                
            elif item['type'] == 'extra':
                extra = item['data']
                
                ws.cell(row=row, column=1, value='').border = thin_border
                
                cell = ws.cell(row=row, column=2, value=extra.get('description', ''))
                cell.border = thin_border
                cell.font = Font(size=8, italic=True)
                
                ws.cell(row=row, column=3, value='').border = thin_border
                ws.cell(row=row, column=4, value='').border = thin_border
                
                cell = ws.cell(row=row, column=5, value=int(extra.get('amount', 0)))
                cell.border = thin_border
                cell.font = Font(size=8)
                cell.alignment = Alignment(horizontal='right')
                
                ws.cell(row=row, column=6, value='').border = thin_border
                
            else:  # blank row
                for col in range(1, 7):
                    ws.cell(row=row, column=col, value='').border = thin_border
            
            row += 1
        
        # Fill remaining rows to match page height
        remaining = ROWS_PER_PAGE - len(rows)
        for _ in range(max(0, remaining)):
            for col in range(1, 7):
                ws.cell(row=row, column=col, value='').border = thin_border
            row += 1
    
    # Empty row before footer
    row += 1
    
    # === FOOTER ===
    ws[f'A{row}'] = f"Page {page_num} of {total_pages}"
    ws[f'A{row}'].font = Font(size=8, color='666666')
    
    ws[f'E{row}'] = "For"
    ws[f'E{row}'].font = Font(size=8)
    ws[f'E{row}'].alignment = Alignment(horizontal='right')
    row += 1
    
    ws[f'E{row}'] = company.get('company_name', '')
    ws[f'E{row}'].font = Font(bold=True, size=8)
    ws[f'E{row}'].alignment = Alignment(horizontal='right')
    
    # Set row heights (approximate A4 proportions)
    for r in range(1, row + 1):
        ws.row_dimensions[r].height = 15
    
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


@api_router.get("/invoices/{bill_number}/excel")
async def export_invoice_excel(bill_number: int, current_user: dict = Depends(get_current_user)):
    """Export full invoice as single Excel file"""
    invoice = await db.invoices.find_one({"bill_number": bill_number}, {"_id": 0})
    if not invoice:
        raise HTTPException(status_code=404, detail="Invoice not found")
    
    company = await db.company_settings.find_one({}, {"_id": 0})
    if not company:
        raise HTTPException(status_code=400, detail="Company settings not configured")
    
    # Use shared template logic to flatten and paginate
    regular_trips = invoice.get('regular_trips', [])
    dispatch_trips = invoice.get('dispatch_trips', [])
    
    regular_rows = flatten_trips_with_spacing(regular_trips)
    dispatch_rows = flatten_trips_with_spacing(dispatch_trips)
    all_rows = regular_rows + dispatch_rows
    
    all_trips = regular_trips + dispatch_trips
    grand_total = sum(t.get('final_rent', 0) for t in all_trips)
    
    # Create single workbook with all data
    wb = Workbook()
    ws = wb.active
    ws.title = f"Invoice {bill_number}"
    
    bill_date = invoice.get('bill_date', datetime.now().strftime('%Y-%m-%d'))
    
    # Styles
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    header_fill = PatternFill(start_color='E2E8F0', end_color='E2E8F0', fill_type='solid')
    
    # Column widths (synced with HTML template)
    ws.column_dimensions['A'].width = 8.4
    ws.column_dimensions['B'].width = 32
    ws.column_dimensions['C'].width = 13
    ws.column_dimensions['D'].width = 10
    ws.column_dimensions['E'].width = 10
    ws.column_dimensions['F'].width = 10
    
    row = 1
    
    # Header
    ws.merge_cells(f'A{row}:F{row}')
    ws[f'A{row}'] = company.get('company_name', '')
    ws[f'A{row}'].font = Font(bold=True, size=14)
    ws[f'A{row}'].alignment = Alignment(horizontal='center')
    row += 1
    
    ws.merge_cells(f'A{row}:F{row}')
    ws[f'A{row}'] = company.get('company_address', '')
    ws[f'A{row}'].font = Font(size=8)
    ws[f'A{row}'].alignment = Alignment(horizontal='center')
    row += 1
    
    ws[f'F{row}'] = f"Mobile: {company.get('mobile', '')}"
    ws[f'F{row}'].font = Font(size=8)
    ws[f'F{row}'].alignment = Alignment(horizontal='right')
    row += 2
    
    # Client info
    ws.merge_cells(f'A{row}:D{row}')
    ws[f'A{row}'] = f"TO, {company.get('client_name', '')}"
    ws[f'A{row}'].font = Font(bold=True, size=9)
    ws[f'A{row}'].border = thin_border
    ws[f'E{row}'] = f"No. {bill_number}"
    ws[f'E{row}'].font = Font(bold=True, size=9)
    ws[f'E{row}'].alignment = Alignment(horizontal='right')
    ws[f'E{row}'].border = thin_border
    ws[f'F{row}'].border = thin_border
    row += 1
    
    ws.merge_cells(f'A{row}:D{row}')
    ws[f'A{row}'] = company.get('client_address', '')
    ws[f'A{row}'].font = Font(size=8)
    ws[f'A{row}'].border = thin_border
    ws[f'E{row}'] = f"Date: {format_date(bill_date)}"
    ws[f'E{row}'].font = Font(size=8)
    ws[f'E{row}'].alignment = Alignment(horizontal='right')
    ws[f'E{row}'].border = thin_border
    ws[f'F{row}'].border = thin_border
    row += 2
    
    # Table headers
    headers = ['Date', 'Description', 'Vehicle No', 'Ch.No', 'Amount', 'Weight']
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=row, column=col_idx, value=header)
        cell.font = Font(bold=True, size=8)
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center' if col_idx != 5 else 'right')
    row += 1
    
    # Data rows
    for item in all_rows:
        if item['type'] == 'trip':
            trip = item['data']
            desc = f"{trip.get('from_location', '')} TO {trip.get('to_location', '')}"
            
            ws.cell(row=row, column=1, value=format_date(trip.get('date', ''))).border = thin_border
            ws.cell(row=row, column=1).font = Font(size=8)
            
            cell = ws.cell(row=row, column=2, value=desc)
            cell.border = thin_border
            cell.font = Font(size=8)
            cell.alignment = Alignment(wrap_text=True)
            
            ws.cell(row=row, column=3, value=trip.get('vehicle', '')).border = thin_border
            ws.cell(row=row, column=3).font = Font(size=8)
            
            cell = ws.cell(row=row, column=4, value=trip.get('challan_number', '') or '')
            cell.border = thin_border
            cell.font = Font(size=8)
            cell.alignment = Alignment(wrap_text=True)
            
            cell = ws.cell(row=row, column=5, value=int(trip.get('base_rent', 0)))
            cell.border = thin_border
            cell.font = Font(size=8)
            cell.alignment = Alignment(horizontal='right')
            
            ws.cell(row=row, column=6, value=trip.get('weight', '')).border = thin_border
            ws.cell(row=row, column=6).font = Font(size=8)
            
        elif item['type'] == 'extra':
            extra = item['data']
            ws.cell(row=row, column=1, value='').border = thin_border
            
            cell = ws.cell(row=row, column=2, value=extra.get('description', ''))
            cell.border = thin_border
            cell.font = Font(size=8, italic=True)
            
            ws.cell(row=row, column=3, value='').border = thin_border
            ws.cell(row=row, column=4, value='').border = thin_border
            
            cell = ws.cell(row=row, column=5, value=int(extra.get('amount', 0)))
            cell.border = thin_border
            cell.font = Font(size=8)
            cell.alignment = Alignment(horizontal='right')
            
            ws.cell(row=row, column=6, value='').border = thin_border
        else:
            for col in range(1, 7):
                ws.cell(row=row, column=col, value='').border = thin_border
        row += 1
    
    # Total row
    row += 1
    ws.merge_cells(f'A{row}:D{row}')
    ws[f'A{row}'] = 'TOTAL'
    ws[f'A{row}'].font = Font(bold=True, size=9)
    ws[f'A{row}'].alignment = Alignment(horizontal='right')
    ws[f'A{row}'].fill = header_fill
    ws[f'A{row}'].border = thin_border
    
    ws[f'E{row}'] = int(grand_total)
    ws[f'E{row}'].font = Font(bold=True, size=9)
    ws[f'E{row}'].alignment = Alignment(horizontal='right')
    ws[f'E{row}'].fill = header_fill
    ws[f'E{row}'].border = thin_border
    
    ws[f'F{row}'] = ''
    ws[f'F{row}'].fill = header_fill
    ws[f'F{row}'].border = thin_border
    row += 2
    
    # Footer
    ws[f'E{row}'] = "For"
    ws[f'E{row}'].font = Font(size=8)
    ws[f'E{row}'].alignment = Alignment(horizontal='right')
    row += 1
    ws[f'E{row}'] = company.get('company_name', '')
    ws[f'E{row}'].font = Font(bold=True, size=8)
    ws[f'E{row}'].alignment = Alignment(horizontal='right')
    
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    
    return StreamingResponse(
        output,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename=Bill_{bill_number}.xlsx"}
    )

@api_router.get("/invoices/{bill_number}/zip")
async def export_invoice_zip(bill_number: int, current_user: dict = Depends(get_current_user)):
    """Generate ZIP with separate Excel files for each A4 page"""
    invoice = await db.invoices.find_one({"bill_number": bill_number}, {"_id": 0})
    if not invoice:
        raise HTTPException(status_code=404, detail="Invoice not found")
    
    company = await db.company_settings.find_one({}, {"_id": 0})
    if not company:
        raise HTTPException(status_code=400, detail="Company settings not configured")
    
    # Use shared template logic
    regular_trips = invoice.get('regular_trips', [])
    dispatch_trips = invoice.get('dispatch_trips', [])
    
    regular_rows = flatten_trips_with_spacing(regular_trips)
    dispatch_rows = flatten_trips_with_spacing(dispatch_trips)
    
    regular_pages = paginate_rows(regular_rows) if regular_rows else []
    dispatch_pages = paginate_rows(dispatch_rows) if dispatch_rows else []
    
    all_trips = regular_trips + dispatch_trips
    grand_total = sum(t.get('final_rent', 0) for t in all_trips)
    
    total_pages = len(regular_pages) + len(dispatch_pages) + 1  # +1 for total page
    
    # Create ZIP in memory
    zip_buffer = io.BytesIO()
    
    with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
        current_page = 1
        
        # Regular trip pages
        for page_rows in regular_pages:
            excel_buffer = create_excel_page(
                invoice, company, page_rows,
                current_page, total_pages, is_total_page=False
            )
            zip_file.writestr(f"Bill_{bill_number}_Page_{current_page}.xlsx", excel_buffer.getvalue())
            current_page += 1
        
        # Dispatch trip pages
        for page_rows in dispatch_pages:
            excel_buffer = create_excel_page(
                invoice, company, page_rows,
                current_page, total_pages, is_total_page=False
            )
            zip_file.writestr(f"Bill_{bill_number}_Page_{current_page}.xlsx", excel_buffer.getvalue())
            current_page += 1
        
        # Total page
        excel_buffer = create_excel_page(
            invoice, company, [],
            total_pages, total_pages, is_total_page=True, grand_total=grand_total
        )
        zip_file.writestr(f"Bill_{bill_number}_Page_{total_pages}_Total.xlsx", excel_buffer.getvalue())
    
    zip_buffer.seek(0)
    
    return StreamingResponse(
        zip_buffer,
        media_type="application/zip",
        headers={"Content-Disposition": f"attachment; filename=Bill_{bill_number}.zip"}
    )


@api_router.get("/invoices/{bill_number}/html")
async def get_invoice_html(bill_number: int, current_user: dict = Depends(get_current_user)):
    """Get invoice as HTML (for preview and debugging)"""
    invoice = await db.invoices.find_one({"bill_number": bill_number}, {"_id": 0})
    if not invoice:
        raise HTTPException(status_code=404, detail="Invoice not found")
    
    company = await db.company_settings.find_one({}, {"_id": 0})
    if not company:
        raise HTTPException(status_code=400, detail="Company settings not configured")
    
    html_content = generate_full_invoice_html(invoice, company)
    return HTMLResponse(content=html_content)


@api_router.get("/invoices/{bill_number}/preview-data")
async def get_invoice_preview_data(bill_number: int, current_user: dict = Depends(get_current_user)):
    """Get structured invoice data for frontend rendering"""
    invoice = await db.invoices.find_one({"bill_number": bill_number}, {"_id": 0})
    if not invoice:
        raise HTTPException(status_code=404, detail="Invoice not found")
    
    company = await db.company_settings.find_one({}, {"_id": 0})
    if not company:
        raise HTTPException(status_code=400, detail="Company settings not configured")
    
    return get_invoice_data_for_frontend(invoice, company)

@api_router.get("/invoices/{bill_number}/pdf")
async def download_invoice_pdf(bill_number: int, current_user: dict = Depends(get_current_user)):
    invoice = await db.invoices.find_one({"bill_number": bill_number}, {"_id": 0})
    if not invoice:
        raise HTTPException(status_code=404, detail="Invoice not found")
    
    company = await db.company_settings.find_one({}, {"_id": 0})
    if not company:
        raise HTTPException(status_code=400, detail="Company settings not configured")
    
    pdf_buffer = generate_invoice_pdf(invoice, company)
    
    return StreamingResponse(
        pdf_buffer,
        media_type="application/pdf",
        headers={"Content-Disposition": f"attachment; filename=invoice_{bill_number}.pdf"}
    )

# ============ USERS MANAGEMENT (ADMIN ONLY) ============

@api_router.get("/users", response_model=List[UserResponse])
async def get_users(current_user: dict = Depends(get_admin_user)):
    users = await db.users.find({}, {"_id": 0, "password": 0}).to_list(100)
    return users

@api_router.post("/users", response_model=UserResponse)
async def create_user(user: UserCreate, current_user: dict = Depends(get_admin_user)):
    existing = await db.users.find_one({"username": user.username})
    if existing:
        raise HTTPException(status_code=400, detail="Username already exists")
    
    doc = {
        "username": user.username,
        "password": get_password_hash(user.password),
        "role": user.role
    }
    await db.users.insert_one(doc)
    return {"username": user.username, "role": user.role}

@api_router.delete("/users/{username}")
async def delete_user(username: str, current_user: dict = Depends(get_admin_user)):
    if username in ["admin", "operator"]:
        raise HTTPException(status_code=400, detail="Cannot delete default users")
    await db.users.delete_one({"username": username})
    return {"message": "User deleted successfully"}

# ============ DASHBOARD STATS ============

@api_router.get("/dashboard/stats")
async def get_dashboard_stats(current_user: dict = Depends(get_current_user)):
    total_trips = await db.trips.count_documents({})
    total_vehicles = await db.vehicles.count_documents({})
    total_routes = await db.routes.count_documents({})
    total_invoices = await db.invoices.count_documents({})
    
    # Recent trips
    recent_trips = await db.trips.find({}, {"_id": 0}).sort("date", -1).limit(5).to_list(5)
    
    return {
        "total_trips": total_trips,
        "total_vehicles": total_vehicles,
        "total_routes": total_routes,
        "total_invoices": total_invoices,
        "recent_trips": recent_trips
    }

app.include_router(api_router)

app.add_middleware(
    CORSMiddleware,
    allow_credentials=True,
    allow_origins=os.environ.get('CORS_ORIGINS', '*').split(','),
    allow_methods=["*"],
    allow_headers=["*"],
)

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

@app.on_event("shutdown")
async def shutdown_db_client():
    client.close()