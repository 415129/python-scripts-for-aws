import json
import boto3
from decimal import Decimal
from typing import Optional, Tuple
from pathlib import Path


def _load_marketplace_fees() -> dict:
    """
    Load marketplace software fees from marketplace_fees.json file.
    Returns empty dict if file not found.
    """
    fees_file = Path(__file__).parent / "marketplace_fees.json"
    if fees_file.exists():
        try:
            with open(fees_file, 'r') as f:
                data = json.load(f)
                return data.get("marketplace_fees", {})
        except Exception as e:
            print(f"  [WARNING] Could not load marketplace_fees.json: {e}")
            return {}
    return {}


# Load fees from external file (not hardcoded)
MARKETPLACE_FEES = _load_marketplace_fees()


def _first_price_usd_from_price_list(price_list_item: str) -> Optional[float]:
    """
    Parse a single PriceList JSON string from GetProducts and return the first USD on-demand price per unit (hour).
    Returns None if not found.
    """
    obj = json.loads(price_list_item)
    terms = obj.get("terms", {}).get("OnDemand", {})
    if not terms:
        return None
    # Grab first term → first priceDimension → USD
    term = next(iter(terms.values()))
    pdims = term.get("priceDimensions", {})
    if not pdims:
        return None
    pd = next(iter(pdims.values()))
    price_str = pd.get("pricePerUnit", {}).get("USD")
    if price_str is None:
        return None
    try:
        return float(Decimal(price_str))
    except Exception:
        return None


def _pricing_client():
    # Pricing API endpoints exist only in us-east-1 and ap-south-1
    return boto3.client("pricing", region_name="us-east-1")


def get_ec2_ondemand_hourly(
    instance_type: str,
    location: str = "US East (N. Virginia)",
    operating_system: str = "RHEL",
    tenancy: str = "Shared",
    pre_installed_sw: str = "NA",
) -> Optional[float]:
    """
    Returns the EC2 On-Demand hourly price for a given instance type, OS, and location.
    Defaults tailored for RHEL on shared tenancy. Returns None if not found.
    """
    client = _pricing_client()
    # Build filters per Pricing Query API
    filters = [
        {"Type": "TERM_MATCH", "Field": "instanceType", "Value": instance_type},
        {"Type": "TERM_MATCH", "Field": "location", "Value": location},
        {"Type": "TERM_MATCH", "Field": "operatingSystem", "Value": operating_system},
        {"Type": "TERM_MATCH", "Field": "tenancy", "Value": tenancy},
        {"Type": "TERM_MATCH", "Field": "preInstalledSw", "Value": pre_installed_sw},
        {"Type": "TERM_MATCH", "Field": "capacitystatus", "Value": "Used"},
        {"Type": "TERM_MATCH", "Field": "termType", "Value": "OnDemand"},
    ]
    resp = client.get_products(ServiceCode="AmazonEC2", Filters=filters, MaxResults=100)
    for item in resp.get("PriceList", []):
        price = _first_price_usd_from_price_list(item)
        if price is not None:
            return price
    # If paginated, you could loop on NextToken here.
    return None


def get_marketplace_ami_hourly(
    product_title_contains: str,
    instance_type: str,
    location: str = "US East (N. Virginia)",
) -> Optional[float]:
    """
    Returns the AWS Marketplace AMI hourly *software* fee for a given AMI (by title match),
    instance type, and location. Returns None if not found.

    NOTE: AWS Pricing API does not expose marketplace product pricing through GetProducts.
    This function tries a fee mapping loaded from marketplace_fees.json, then falls back to
    the Pricing API (which rarely works). For products not in the mapping, manual lookup 
    from AWS Marketplace is required and the fee should be added to marketplace_fees.json.
    """
    title_lc = product_title_contains.lower()
    
    # Try hardcoded mapping first (fastest and most reliable)
    for product_key, fee in MARKETPLACE_FEES.items():
        if product_key in title_lc:
            print(f"  [DEBUG] Found in marketplace fee mapping: {fee} USD/hr")
            return fee
    
    # Try Pricing API as fallback
    print(f"  [DEBUG] Not in static mapping. Trying Pricing API...")
    client = _pricing_client()
    filters = [
        {"Type": "TERM_MATCH", "Field": "productFamily", "Value": "Software"},
        {"Type": "TERM_MATCH", "Field": "usagetype", "Value": f"SoftwareUsage:{instance_type}"},
        {"Type": "TERM_MATCH", "Field": "location", "Value": location},
    ]

    resp = client.get_products(ServiceCode="AmazonEC2", Filters=filters, MaxResults=100)
    products_found = resp.get("PriceList", [])
    
    if products_found:
        print(f"  [DEBUG] Found {len(products_found)} product(s) via API")
        for item in products_found:
            obj = json.loads(item)
            attrs = obj.get("product", {}).get("attributes", {})
            cand_title = (
                attrs.get("productTitle")
                or attrs.get("title")
                or attrs.get("softwareName")
                or ""
            )
            print(f"  [DEBUG] Checking: {cand_title}")
            if title_lc in str(cand_title).lower():
                print(f"  [DEBUG] Title match!")
                price = _first_price_usd_from_price_list(item)
                if price is not None:
                    return price

        # Try first result if no title match
        print(f"  [DEBUG] Trying first available result...")
        for item in products_found:
            price = _first_price_usd_from_price_list(item)
            if price is not None:
                return price
    
    print(f"  [DEBUG] Marketplace fee not found. Manual lookup required from AWS Marketplace.")
    return None


def get_marketplace_ami_total_hourly(
    product_title_contains: str,
    instance_type: str,
    location: str = "US East (N. Virginia)",
    operating_system: str = "RHEL",
) -> Tuple[Optional[float], Optional[float], Optional[float]]:
    """
    Convenience wrapper: returns (ec2_price, marketplace_fee, total).
    Note: If marketplace_fee is not found, only ec2_price is returned (total will be None).
    """
    ec2_price = get_ec2_ondemand_hourly(
        instance_type=instance_type,
        location=location,
        operating_system=operating_system,
    )
    mkt_fee = get_marketplace_ami_hourly(
        product_title_contains=product_title_contains,
        instance_type=instance_type,
        location=location,
    )
    total = (ec2_price + mkt_fee) if (ec2_price is not None and mkt_fee is not None) else None
    return ec2_price, mkt_fee, total


if __name__ == "__main__":
    # Examples for your two rows (adjust the location string to your target Region in AWS console wording):
    product = "CIS Hardened Image STIG on Red Hat Enterprise Linux 8"

    for itype in ["c5n.4xlarge", "m6i.8xlarge", "m6a.xlarge"]:
        ec2, fee, total = get_marketplace_ami_total_hourly(
            product_title_contains=product,
            instance_type=itype,
            location="US East (N. Virginia)",
            operating_system="RHEL",
        )
        print(f"{product} on {itype} in us-east-1:")
        print(f"  EC2 On-Demand (RHEL):   {ec2!r} USD/hr")
        print(f"  Marketplace software:   {fee!r} USD/hr")
        print(f"  ------------------------------")
        print(f"  TOTAL:                  {total!r} USD/hr\n")
