from fastapi import FastAPI, HTTPException, Request
from fastapi.exceptions import RequestValidationError
from fastapi.responses import JSONResponse
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel, Field
from typing import List, Optional, Any
import requests
import logging
import os

# Configure logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

app = FastAPI()

@app.exception_handler(RequestValidationError)
async def validation_exception_handler(request: Request, exc: RequestValidationError):
    logger.error(f"Validation Error: {exc.errors()}")
    logger.error(f"Request Body: {await request.body()}")
    return JSONResponse(
        status_code=422,
        content={"detail": exc.errors()},
    )

# CORS configuration
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],  # In production, specify your frontend domain
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Oracle Configuration
ORACLE_BASE_URL = "https://eijs-test.fa.em2.oraclecloud.com"
ORACLE_USER = "maina@inspiraenterprise.com"
ORACLE_PASS = "Welcome@123"

# Data Models
from pydantic import BaseModel, Field, validator

# Data Models
class ProjectDFF(BaseModel):
    PROJECT_ID: Optional[Any] = Field(None, alias="_PROJECT_ID")
    EXPENDITURE_ITEM_DATE: Optional[str] = Field(None, alias="_EXPENDITURE_ITEM_DATE")
    EXPENDITURE_TYPE_ID: Optional[Any] = Field(None, alias="_EXPENDITURE_TYPE_ID")
    ORGANIZATION_ID: Optional[Any] = Field(None, alias="_ORGANIZATION_ID")
    TASK_ID: Optional[Any] = Field(None, alias="_TASK_ID")
    #CONTRACT_ID: Optional[Any] = Field(None, alias="_CONTRACT_ID")

class Distribution(BaseModel):
    DistributionNumber: Optional[int] = 1
    DeliverToLocation: Optional[str] = "IEIPL MUMBAI WH"
    Quantity: Optional[float] = 2
    POChargeAccount: Optional[str] = "1001-41110102-9999-9999-1090-9999-9999-9999"
    Requester: Optional[str] = None
    projectDFF: Optional[List[ProjectDFF]] = None

    @validator('Requester', pre=True)
    def empty_str_to_none(cls, v):
        if v == "":
            return None
        return v

class Schedule(BaseModel):
    ScheduleNumber: Optional[int] = 1
    ProductType: Optional[str] = "Goods"
    Quantity: Optional[float] = None
    ShipToOrganization: Optional[str] = "MUMBAI"
    ShipToLocation: Optional[str] = "IEIPL MUMBAI WH"
    DestinationType: Optional[str] = "EXPENSE"
    #DestinationTypeCode: Optional[str] = "EXPENSE"
    InvoiceMatchOption: Optional[str] = None
    InvoiceMatchOptionCode: Optional[str] = "P"
    MatchApprovalLevel: Optional[str] = "2 Way"
    ReceiptRequiredFlag: Optional[bool] = False
    InspectionRequiredFlag: Optional[bool] = True
    ReceiptRoutingId: Optional[int] = 1
    ReceiptCloseTolerancePercent: Optional[float] = 0
    InvoiceCloseTolerancePercent: Optional[float] = 0
    RequestedDeliveryDate: Optional[str] = None
    distributions: List[Distribution] = []

class LineItem(BaseModel):
    LineNumber: Optional[Any] = None
    LineType: Optional[str] = "Goods"
    Description: Optional[str] = None
    CategoryCode: Optional[str] = None
    UOM: Optional[str] = None
    UOMCode: Optional[str] = None
    Quantity: Optional[float] = None
    Price: Optional[float] = None
    Category: Optional[str] = None
    Item: Optional[str] = None
    NegotiatedFlag: Optional[Any] = None
    schedules: List[Schedule] = []

class POSubmission(BaseModel):
    poNumber: str
    lines: List[LineItem]

@app.get("/")
def read_root():
    return {"message": "PO Line Import Backend is running"}

@app.post("/process-lines")
async def process_lines(submission: POSubmission):
    logger.info(f"Received submission for PO: {submission.poNumber} with {len(submission.lines)} lines")
    
    try:
        # Step 1: Get PO Header ID
        header_id = get_po_header_id(submission.poNumber)
        if not header_id:
            raise HTTPException(status_code=404, detail=f"PO Number {submission.poNumber} not found in Oracle.")
        
        logger.info(f"Found POHeaderId: {header_id}")

        # Step 2: Create Line Items
        created_count = 0
        errors = []

        for line in submission.lines:
            success, error_msg = create_line_item(header_id, line)
            if success:
                created_count += 1
            else:
                errors.append(f"Line {line.LineNumber}: {error_msg}")

        if created_count == 0 and len(submission.lines) > 0:
             # Even if all failed, we return 200 with error details so frontend can show them
             # Or we can keep 500 but with detail. 
             # Let's return a success structure but with status 'partial' or 'error'
             pass 

        return {
            "status": "success" if len(errors) == 0 else "partial_success",
            "message": f"Processed PO {submission.poNumber}. Created {created_count}/{len(submission.lines)} lines.",
            "poHeaderId": header_id,
            "errors": errors
        }

    except HTTPException as he:
        raise he
    except Exception as e:
        logger.error(f"Error processing PO: {str(e)}")
        raise HTTPException(status_code=500, detail=str(e))

def get_po_header_id(order_number):
    url = f"{ORACLE_BASE_URL}/fscmRestApi/resources/latest/purchaseOrders?q=OrderNumber='{order_number}'"
    try:
        response = requests.get(url, auth=(ORACLE_USER, ORACLE_PASS))
        response.raise_for_status()
        data = response.json()
        
        if "items" in data and len(data["items"]) > 0:
            return data["items"][0].get("POHeaderId")
        return None
    except requests.exceptions.RequestException as e:
        logger.error(f"Oracle GET API Error: {e}")
        raise

@app.on_event("startup")
async def startup_event():
    load_project_mapping()
    load_expenditure_mapping()
    load_organization_mapping()

PROJECT_MAPPING = {}
EXPENDITURE_MAPPING = {}
ORGANIZATION_MAPPING = {}

def load_project_mapping():
    global PROJECT_MAPPING
    mapping_file = "backend/project_mapping.xlsx"
    try:
        import pandas as pd
        if os.path.exists(mapping_file):
            df = pd.read_excel(mapping_file)
            # Create a dictionary mapping ProjectNumber (string) -> ProjectId (string)
            PROJECT_MAPPING = dict(zip(df["ProjectNumber"].astype(str), df["ProjectId"].astype(str)))
            logger.info(f"Loaded {len(PROJECT_MAPPING)} project mappings.")
        else:
            logger.warning(f"Mapping file {mapping_file} not found.")
    except Exception as e:
        logger.error(f"Failed to load project mapping: {e}")

def load_expenditure_mapping():
    global EXPENDITURE_MAPPING
    mapping_file = "backend/expenditure_mapping.xlsx"
    try:
        import pandas as pd
        if os.path.exists(mapping_file):
            df = pd.read_excel(mapping_file)
            # Map ExpenditureTypeName -> ExpenditureTypeId
            EXPENDITURE_MAPPING = dict(zip(df["ExpenditureTypeName"].astype(str), df["ExpenditureTypeId"].astype(str)))
            logger.info(f"Loaded {len(EXPENDITURE_MAPPING)} expenditure mappings.")
        else:
            logger.warning(f"Mapping file {mapping_file} not found.")
    except Exception as e:
        logger.error(f"Failed to load expenditure mapping: {e}")

def load_organization_mapping():
    global ORGANIZATION_MAPPING
    mapping_file = "backend/organization_mapping.xlsx"
    try:
        import pandas as pd
        if os.path.exists(mapping_file):
            df = pd.read_excel(mapping_file)
            # Map OrganizationName -> OrganizationId
            ORGANIZATION_MAPPING = dict(zip(df["OrganizationName"].astype(str), df["OrganizationId"].astype(str)))
            logger.info(f"Loaded {len(ORGANIZATION_MAPPING)} organization mappings.")
        else:
            logger.warning(f"Mapping file {mapping_file} not found.")
    except Exception as e:
        logger.error(f"Failed to load organization mapping: {e}")

def create_line_item(po_header_id, line_item: LineItem):
    url = f"{ORACLE_BASE_URL}/fscmRestApi/resources/11.13.18.05/draftPurchaseOrders/{po_header_id}/child/lines"
    
    # Pre-process payload to handle Project Number, Expenditure Name, and Organization Name lookup
    if line_item.schedules:
        for schedule in line_item.schedules:
            if schedule.distributions:
                for dist in schedule.distributions:
                    if dist.projectDFF:
                        for proj in dist.projectDFF:
                            # 1. Project Number Lookup
                            raw_id = str(proj.PROJECT_ID) if proj.PROJECT_ID is not None else ""
                            if raw_id in PROJECT_MAPPING:
                                logger.info(f"Mapping Project Number '{raw_id}' to ID '{PROJECT_MAPPING[raw_id]}'")
                                proj.PROJECT_ID = PROJECT_MAPPING[raw_id]
                            elif raw_id and raw_id not in PROJECT_MAPPING and len(raw_id) < 15: # Simple heuristic: IDs are usually long
                                # Strict validation for Project
                                error_msg = f"Project ID not found for: {raw_id}"
                                logger.error(error_msg)
                                return False, error_msg

                            # 2. Expenditure Name Lookup
                            raw_exp_type = str(proj.EXPENDITURE_TYPE_ID) if proj.EXPENDITURE_TYPE_ID is not None else ""
                            if raw_exp_type in EXPENDITURE_MAPPING:
                                logger.info(f"Mapping Expenditure Name '{raw_exp_type}' to ID '{EXPENDITURE_MAPPING[raw_exp_type]}'")
                                proj.EXPENDITURE_TYPE_ID = EXPENDITURE_MAPPING[raw_exp_type]
                            else:
                                if raw_exp_type and not raw_exp_type.isdigit():
                                     error_msg = f"Expenditure Type ID not found for name: {raw_exp_type}"
                                     logger.error(error_msg)
                                     #return False, error_msg # Let's keep strict validation in consistent style if wanted 

                            # 3. Organization Name Lookup
                            raw_org = str(proj.ORGANIZATION_ID) if proj.ORGANIZATION_ID is not None else ""
                            if raw_org in ORGANIZATION_MAPPING:
                                logger.info(f"Mapping Organization Name '{raw_org}' to ID '{ORGANIZATION_MAPPING[raw_org]}'")
                                proj.ORGANIZATION_ID = ORGANIZATION_MAPPING[raw_org]
                            else:
                                if raw_org and not raw_org.isdigit():
                                     error_msg = f"Organization ID not found for name: {raw_org}"
                                     logger.error(error_msg)
                                     return False, error_msg

    # Use Pydantic's model_dump to handle nested structure, aliasing, and exclusion of None values
    payload = line_item.model_dump(by_alias=True, exclude_none=True)

    headers = {
        "Content-Type": "application/json"
    }

    try:
        logger.info(f"Creating line item with payload: {payload}")
        response = requests.post(url, auth=(ORACLE_USER, ORACLE_PASS), json=payload, headers=headers)
        
        if response.status_code in [200, 201]:
            logger.info(f"Line item {line_item.LineNumber} created successfully.")
            return True, None
        else:
            error_details = response.text
            logger.error(f"Oracle POST API Failed for line {line_item.LineNumber}: {response.status_code} - {error_details}")
            return False, f"{response.status_code} - {error_details}"
    except requests.exceptions.RequestException as e:
        logger.error(f"Oracle POST API Error: {e}")
        return False, str(e)

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)
