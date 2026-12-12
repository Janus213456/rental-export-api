from fastapi import FastAPI
from fastapi.responses import FileResponse
from pydantic import BaseModel
from openpyxl import load_workbook
from datetime import date
from typing import Literal, Optional
from decimal import Decimal
from uuid import uuid4
from fastapi import HTTPException
from pydantic import Field
import os
import re

app = FastAPI()

@app.get("/")
def root():
    return {"status": "Rental API is running"}

class NegotiatedFees(BaseModel):
    package: Literal["Gold","Platinum","Diamond","Custom"]
    placement: Literal["percent","rand"]
    management: Literal["percent","rand"]
    renewal: Literal["percent","rand"]

class RentalPayload(BaseModel):
    unit_number: str
    complex_name: str
    property_address: str
    occupation_date: str
    marketing_amount: float
    owner_pocket_amount: float
    lease_term: int
    placement_fee: float
    management_fee: float
    tenrisk: Optional[bool] = None
    insurance_option: Optional[Literal["none", "standard", "premium", "other"]] = None
    other_premium: Optional[Decimal] = Field(default=None, gt=0, max_digits=11, decimal_places=2)
    renewal_fee: float
    placement_term: int
    negotiated: Optional[NegotiatedFees] = None

@app.post("/export-rental-calc")
def export_rental_calc(data: RentalPayload):
    fees = data.negotiated
    gold = fees.package == "Gold" if fees else data.management_fee == 0
    if fees:
        if gold and (data.management_fee != 0 or fees.management != "percent"):
            raise HTTPException(422,"Gold has no management fee.")
        for name in ("placement","management","renewal"):
            amount = Decimal(str(getattr(data,name+"_fee")))
            fixed = getattr(fees,name) == "rand"
            if not amount.is_finite() or amount < 0 or amount > (999999999.99 if fixed else 1) or amount.as_tuple().exponent < (-2 if fixed else -4):
                raise HTTPException(422,"Invalid negotiated fee.")
        gross = Decimal(str(data.marketing_amount))
        charge = Decimal(str(data.management_fee))
        if fees.management == "percent":
            charge *= gross
        if not gross.is_finite() or gross <= 0 or data.owner_pocket_amount <= 0 or abs(gross-charge*Decimal("1.15")-Decimal(str(data.owner_pocket_amount))) > Decimal("0.005"):
            raise HTTPException(422,"Check monthly management and net rental.")
    option = data.insurance_option or ("standard" if data.tenrisk else "none")
    if gold:
        option = "none"
    elif data.tenrisk is True and option != "standard":
        raise HTTPException(422, "Use insurance_option alone for new requests.")
    if option == "other" and data.other_premium is None:
        raise HTTPException(422, "Other requires the final VAT-inclusive monthly premium.")
    if not gold and option != "other" and data.other_premium is not None:
        raise HTTPException(422, "Only Other accepts a manual premium.")
    base_dir = os.path.dirname(os.path.abspath(__file__))
    template = os.path.join(base_dir, "Rental Calc Template.xlsx")

    output_dir = os.path.join(base_dir, "generated_files")
    os.makedirs(output_dir, exist_ok=True)

    output_path = os.path.join(output_dir, f"Rental_Calc_{uuid4().hex}.xlsx")
    wb = load_workbook(template)
    ws = wb.active

    ws["B4"] = data.unit_number
    ws["B5"] = data.complex_name
    ws["B6"] = data.property_address
    ws["B7"] = date.today().strftime("%d %B %Y")
    ws["B8"] = data.occupation_date

    ws["D11"] = data.marketing_amount
    ws["D12"] = data.owner_pocket_amount
    ws["F11"] = data.lease_term

    ws["B14"] = data.placement_fee
    ws["B15"] = data.management_fee
    ws["A18"] = {"none":"No insurance", "standard":"SecureLet Standard",
                 "premium":"SecureLet Premium", "other":"Other"}[option]
    ws["D18"] = float(data.other_premium) if option == "other" else 0
    if data.insurance_option is None:
        # Legacy clients verify a numeric rate in B16.
        ws["B16"] = 0.035 if option == "standard" else 0
    for cell in ("B4","B5","B6","B8"):
        ws[cell].data_type = "s"
    ws["B20"] = data.renewal_fee

    if gold:
        placement_term = 1
    else:
        placement_term = data.placement_term

    ws["D22"] = placement_term

    if fees:
        ws["A2"] = fees.package.upper() + " | NEGOTIATED FEES EXCLUDING VAT"
        for row, unit, title in [(14,fees.placement,"Placement for full lease"),
                                 (15,fees.management,"Monthly management"),
                                 (20,fees.renewal,"Lease renewal")]:
            fixed = unit == "rand"
            ws[f"A{row}"] = title + (" (fixed rand)" if fixed else " (%)")
            ws[f"B{row}"].number_format = '"R" #,##0.00' if fixed else '0.00%'
            if fixed and row != 20:
                ws[f"D{row}"] = f"=B{row}"
                ws[f"C{row}"] = None
            if row == 20 and fixed:
                ws["D20"] = "FIXED PER RENEWAL, EXCL VAT"
        ws.column_dimensions["B"].width = 17
        if not gold and data.management_fee == 0:
            for key in ("B16","G16"):
                ws[key] = ws[key].value.replace("IF(B15=0,0,", "IF(FALSE,0,")
            ws["G17"] = None
    wb.save(output_path)

    filename = os.path.basename(output_path)

    return {
        "download_url": f"https://rental-export-api.onrender.com/download/{filename}",
        "filename": filename
    }

@app.get("/download/{filename}")
def download_file(filename: str):
    base_dir = os.path.dirname(os.path.abspath(__file__))
    file_path = os.path.join(base_dir, "generated_files", filename)

    if not re.fullmatch(r"Rental_Calc_[a-zA-Z0-9_-]+[.]xlsx", filename) or not os.path.isfile(file_path):
        raise HTTPException(404, "Workbook unavailable")
    return FileResponse(
        file_path,
        filename=filename,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )