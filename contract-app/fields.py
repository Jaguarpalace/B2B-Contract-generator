"""
Every fillable spot in the Fairview Flexi-rental Schedule.

Each field says:
  key    - internal name (used in the template as {{key}})
  label  - what you see on the form
  scope  - "customer" (saved with the customer, reused next time) or "contract" (per contract)
  kind   - text | multi (several lines) | chars (one character per box) | date6 (DDMMYY boxes)
           | date | yn | choice
  target - where it goes in the original Word document (paragraph numbers inside document.xml,
           worked out from the original FVSLPL260821 file; see build_template.py)
"""

# ---- helpers -------------------------------------------------------------------------------

def F(key, label, scope, kind="text", target=None, **kw):
    d = dict(key=key, label=label, scope=scope, kind=kind, target=target)
    d.update(kw)
    return d


GROUPS = []


def group(title, fields):
    GROUPS.append(dict(title=title, fields=fields))


# ---- Page 2: header / hirer --------------------------------------------------------------

group("Contract", [
    F("schedule_no", "Contract Hire Schedule number", "contract",
      target=("runs", 32, {1: "{{schedule_no}}"}, "drop_rest_after", 1), hint="FVSLPL260821_SWB"),
    F("ma_date", "Master agreement dated", "contract", "date",
      target=("ma_date",), hint="Fills the [ 18TH July ] 20[ 26 ] part of the intro"),
])

group("The Hirer", [
    F("hirer_name", "The Hirer (company name)", "customer", target=("para", 39)),
    F("company_number", "Company Number", "customer", target=("para", 44)),
    F("business_activity", "Business Activity", "customer", target=("para", 47, 47)),
    F("trading_as", "Trading as", "customer", target=("para", 50, 47)),
    F("op_address", "Operating Location", "customer", "multi", target=("multi", [53, 54, 55, 56, 57, 58, 59])),
    F("op_postcode", "Operating Location postcode", "customer", "chars",
      target=("chars", [68, 69, 70, 71, 72, 73, 74, 75], 68)),
    F("reg_address", "Registered Address", "customer", "multi", target=("multi", [82, 83, 84, 85, 86], 53)),
    F("reg_postcode", "Registered Address postcode", "customer", "chars",
      target=("chars", [105, 106, 107, 108, 109, 110, 111, 112], 105)),
    F("company_reg_no", "Company Reg. No", "customer", target=("para", 119, 119)),
    F("inv_address", "Invoice Address", "customer", "multi", target=("multi", [124, 125, 126, 127], 53)),
    F("inv_postcode", "Invoice Address postcode", "customer", "chars",
      target=("chars", [146, 147, 148, 149, 150, 151, 152, 153], 105)),
])

group("Contacts", [
    F("c1_name", "Contact Name", "customer", target=("para", 158, 158)),
    F("c1_position", "Position", "customer", target=("para", 161, 158)),
    F("c2_name", "Contact name", "customer", target=("para", 164, 158)),
    F("c_tel", "Telephone Number", "customer", target=("para", 167, 158)),
    F("c_fax", "Fax Number", "customer", target=("para", 170, 158)),
    F("c_mobile", "Mobile Number", "customer", target=("para", 173, 158)),
    F("c_email", "Email", "customer", target=("para", 176, 158)),
    F("c_tel2", "Telephone number (2nd)", "customer", target=("para", 179, 158)),
    F("c_fax2", "Fax Number (2nd)", "customer", target=("para", 182, 158)),
    F("c_mobile2", "Mobile Number (2nd)", "customer", target=("para", 185, 158)),
    F("c3_name", "Contact Name (3rd)", "customer", target=("para", 188, 158)),
    F("c3_position", "Position (3rd)", "customer", target=("para", 191, 158)),
    F("c3_tel", "Telephone Number (3rd)", "customer", target=("para", 194, 158)),
    F("c3_fax", "Fax Number (3rd)", "customer", target=("para", 197, 158)),
    F("c3_mobile", "Mobile Number (3rd)", "customer", target=("para", 200, 158)),
])

# ---- Page 3: insurance -------------------------------------------------------------------

group("Insurance", [
    F("ins_name_address", "Name and address of insurers", "customer", "multi",
      target=("multi", [207, 208, 209], 207)),
    F("ins_postcode", "Insurer postcode", "customer", "chars",
      target=("chars", [365, 367, 369, 371, 373, 377, 379, 381], 365)),
    F("ins_type", "Type of policy", "customer", target=("para", 214, 214)),
    F("ins_policy", "Policy/cover note", "customer", target=("para", 245, 245)),
    F("ins_expiry", "Renewal/expiry date (23:59 hours on the ...)", "customer",
      target=("runs", 336, {2: "{{ins_expiry}}"}), hint="12/05/2027"),
    F("ins_tel", "Telephone number", "customer", target=("para", 277, 277)),
    F("ins_fax", "Fax number", "customer", target=("para", 249, 277)),
    F("ins_mobile", "Mobile number", "customer", target=("para", 305, 277)),
    F("ins_copy", "Copy of insurance provider", "customer", "yn", target=("ins_copy",), default="Yes"),
])

# ---- Page 4: services + hire charges -----------------------------------------------------

SERVICES = [
    ("svc_full_service", "Full service and maintenance", 448),
    ("svc_breakdown", "24-7 Breakdown cover", 601),
    ("svc_out_of_hours", "Out of hours service and maintenance", 573),
    ("svc_replacement", "Replacement vehicle for breakdown (over 24 hours)", 714),
    ("svc_spare", "Spare vehicle provision MOT/service over 24 hours", 686),
    ("svc_mot", "MOT preparation and testing", 853),
    ("svc_delivery", "Delivery and collection for schedule service/MOT", 825),
    ("svc_tyres", "Tyre replacement (due to wear and tear)", 978),
    ("svc_livery", "Livery provision", 1039),
    ("svc_road_fund", "Road fund license", 1158),
    ("svc_telematics", "Telematics", 1102),
    ("svc_repainting", "Repainting", 1219),
    ("svc_other", "Other*", 1286),
    ("svc_if_yes", "*If yes please list", 1351),
]
group("Services included (Y/N)", [
    F(k, lbl, "contract", "yn", target=("runs_text", p, " {{%s}}" % k), default="No") for k, lbl, p in SERVICES
])

group("Details of Hire Charges", [
    F("start_date", "Start date", "contract", "date6",
      target=("chars", [438, 440, 446, 436, 442, 444], 436)),
    F("end_date", "End date", "contract", "date6",
      target=("chars", [571, 569, 567, 565, 563, 561], 436)),
    F("hire_period", "Period of hire (weeks)", "contract", target=("para", 798, 798), hint="52 weeks"),
    F("initial_payment", "Initial payment of", "contract",
      target=("runs", 937, {1: "{{initial_payment}}", 2: ""}), hint="£691.65"),
    F("initial_payable_on", "(excluding VAT) payable on", "contract", "date6",
      target=("chars", [976, 966, 968, 974, 970, 972], 436)),
    F("initial_prior_to", "or prior to the start date of", "contract", "date6",
      target=("chars", [948, 964, 962, 960, 952, 950], 436)),

    F("f1_count", "Followed by (number of payments)", "contract", target=("para", 1035, 1095)),
    F("f1_freq", "Payment frequency", "contract", target=("para", 1095, 1095), hint="Weekly"),
    F("f1_amount", "payments of", "contract", target=("para", 1037, 1037), hint="£691.65"),
    F("f1_day", "payable on the", "contract", target=("para", 1100, 1100), hint="Friday",
      note="Long day names are shrunk to fit the small box"),
    F("f1_each", "of each", "contract", target=("para", 1098, 1098), hint="week"),
    F("f1_commencing", "commencing on", "contract", target=("para", 1247, 1095)),

    F("f2_count", "Then followed by (number of payments)", "contract", target=("para", 1277, 1095)),
    F("f2_freq", "Payment frequency", "contract", target=("para", 1279, 1095)),
    F("f2_amount", "payments of", "contract", target=("runs", 1342, {0: "{{f2_amount}}"}), hint="£"),
    F("f2_day", "payable on the", "contract", target=("para", 1407, 1100)),
    F("f2_each", "of each", "contract", target=("para", 1409, 1098)),
    F("f2_commencing", "commencing on", "contract", target=("para", 1412, 1095)),

    F("misc_cost", "Miscellaneous cost", "contract", "multi",
      target=("multi", [1465, 1466, 1467, 1468, 1469], 1465)),
    F("services_details", "Details of services (black box)", "contract", "multi",
      target=("multi", [1534, 1535, 1536, 1537, 1538], 1535)),
])

group("Telematic & ancillary charges", [
    F("tel_count", "Telematic: payments", "contract", target=("para", 1521, 1521), default="N/A"),
    F("tel_amount", "Telematic: of £", "contract", target=("para", 1519, 1519), default="N/A"),
    F("tel_per", "Telematic: per", "contract", target=("para", 1526, 1526), default="N/A"),
    F("tel_payable_on", "Telematic: payable on", "contract", target=("para", 1524, 1524), default="N/A"),
    F("tel_from", "Telematic: of each [month] from", "contract", target=("para", 1531, 1531), default="N/A"),
    F("tel_from_unit", "Telematic: text after 'from' box", "contract", target=("para", 1529, 1529), default="week"),
    F("anc_count", "Ancillary: payments", "contract", target=("para", 1586, 1586), default="N/A"),
    F("anc_amount", "Ancillary: of £", "contract", target=("para", 1584, 1584), default="N/A"),
    F("anc_per", "Ancillary: per", "contract", target=("para", 1582, 1582), default="N/A"),
    F("anc_payable_on", "Ancillary: payable on", "contract", target=("para", 1580, 1580), default="N/A"),
    F("anc_from", "Ancillary: of each [month] from", "contract", target=("para", 1544, 1544), default="N/A"),
    F("total_charge", "Total Charge", "contract", target=("para", 1596, 1596), hint="£ 691.65"),
    F("total_freq", "Total Charge frequency", "contract", target=("para", 1606, 1606), hint="weekly"),
])

# ---- Pages 5-6: vehicles / ancillary equipment ---------------------------------------------
# handled as tables (43 rows x 5 columns each) - see build_template.py

VEHICLE_COLS = ["Make/Model", "Full description", "Registration", "Chassis/VIN No", "Date of registration"]
VEHICLE_ROWS = 43

# ---- Page 7: additional details + signatures ---------------------------------------------

group("Additional contract details", [
    F("annual_mileage", "Total Vehicle Mileage (Annual) Miles", "contract", target=("para", 2180, 2180), hint="30,000"),
    F("contract_miles", "Contract Usage Miles", "contract", target=("para", 2273, 2180), hint="30,000"),
    F("excess_mileage", "Excess Mileage Charge", "contract", target=("para", 2309, 2309), hint="27p"),
    F("service_location", "Service location", "contract", target=("para", 2346, 2346), default="N/A"),
    F("operator_intervals", "Operators licence service intervals", "contract", target=("para", 2419, 2419), default="N/A"),
    F("purpose", "Purpose of vehicle use", "contract", target=("para", 2458, 2458), hint="Other Business Activities"),
    F("hrs_diesel", "Annual equipment hrs diesel", "contract", target=("para", 2469, 2469), default="N/A"),
    F("hrs_electric", "Annual equipment hrs electric", "contract", target=("para", 2467, 2467), default="N/A"),
    F("excess_diesel", "Excess diesel charge p/hr", "contract", target=("para", 2463, 2463), default="N/A"),
    F("excess_electric", "Excess electric charge p/hr", "contract", target=("para", 2465, 2465), default="N/A"),
    F("doc_fee", "Document fee payable", "contract", target=("para", 2306, 2306), default="N/A"),
    F("deposit_taken", "Deposit taken", "contract", target=("para", 2311, 2311), default="N/A"),
    F("driving_from", "Daily Driving Periods (from)", "contract", target=("para", 2352, 2352), default="N/A"),
    F("driving_to", "Daily Driving Periods (hours to)", "contract", target=("runs", 2350, {2: "{{driving_to}}"}), default="N/A"),
    F("cab_phone", "Cab phone charges", "contract", target=("para", 2385, 2385), default="N/A"),
    F("excess_fuel", "Excess fuel charge (p per litre)", "contract", target=("para", 2423, 2423), default="N/A"),
])

group("Signatures (optional - leave blank to sign by hand)", [
    F("fvsl_name", "For FVSL - Name", "contract", target=("append", 2643, " {{fvsl_name}}")),
    F("fvsl_position", "For FVSL - Position", "contract", target=("runs", 2619, {2: " {{fvsl_position}}"})),
    F("fvsl_date", "For FVSL - Date", "contract", "date6",
      target=("chars", [2617, 2501, 2499, 2493, 2497, 2495], 436)),
    F("hirer_sign_name", "For the Hirer - Name", "contract", target=("append", 2635, " {{hirer_sign_name}}")),
    F("hirer_sign_position", "For the Hirer - Position", "contract", target=("append", 2627, " {{hirer_sign_position}}")),
    F("hirer_sign_date", "For the Hirer - Date", "contract", target=("append", 2510, " {{hirer_sign_date}}")),
])


ALL_FIELDS = [f for g in GROUPS for f in g["fields"]]
FIELD_BY_KEY = {f["key"]: f for f in ALL_FIELDS}
CUSTOMER_KEYS = [f["key"] for f in ALL_FIELDS if f["scope"] == "customer"]
