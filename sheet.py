###############################################################################
#  AWS Monthly Usage Pricing Script
#  Author: [Your Name/Team]
#  Description: Extracts AWS service unit prices from monthly usage Excel report,
#               fetches current prices via AWS Pricing API, and writes results
#               back to the Excel file for analysis.
#  Last Modified: [Date]
###############################################################################

import boto3
import json
from openpyxl import load_workbook
import re
import marketplace

dedicatedfactor = {
    "UGW1-DedicatedUsage:r6i.large": "64",
    "UGW1-DedicatedUsage:m6i.2xlarge": "16",
    "UGW1-DedicatedUsage:r6i.8xlarge": "4",
    "UGW1-DedicatedUsage:m6i.large": "64",
    "UGW1-DedicatedUsage:m5.large": "24",
    "UGW1-DedicatedUsage:r5.xlarge": "24",
    "UGW1-DedicatedUsage:m5.4xlarge": "3",
    "UGW1-DedicatedUsage:m5.2xlarge": "6",
    "UGW1-DedicatedUsage:m5.xlarge": "12",
    "UGW1-DedicatedUsage:r5.2xlarge": "12",
    "UGW1-DedicatedUsage:r5.large": "48",
    "UGW1-DedicatedUsage:m5a.4xlarge": "3"
}


def rdsheavyusuage(ServiceCode, filters1, region_name):
    """
    Fetches RDS heavy usage pricing from AWS Pricing API.
    Returns price per hour for reserved RDS instances.
    """
    pricing_client = boto3.client('pricing', region_name=region_name)
    response = pricing_client.get_products(
        ServiceCode=ServiceCode, Filters=filters1)
    for price in response['PriceList']:
        price = json.loads(price)
        for ReservedOne in price['terms']['Reserved'].values():
            for price_dimensions in ReservedOne['priceDimensions'].values():
                if price_dimensions["description"] == "Upfront Fee":
                    price = (int(float(price_dimensions['pricePerUnit']['USD']))/365/24)
                    return (price)

def ec2dedicatedusuage(ServiceCode, filters1, region_name, usagevalue):
    """
    Fetches EC2 dedicated usage pricing from AWS Pricing API.
    Returns price per unit for dedicated EC2 instances.
    """
    pricing_client = boto3.client('pricing', region_name=region_name)
    response = pricing_client.get_products(ServiceCode=ServiceCode, Filters=filters1)
    for price in response['PriceList']:
        price = json.loads(price)
        for ReservedOne in price['terms']['Reserved'].values():
            if ReservedOne["termAttributes"]["LeaseContractLength"] == "1yr":
                for price_dimensions in ReservedOne['priceDimensions'].values():
                    if price_dimensions["description"] == "Upfront Fee" and price_dimensions["unit"] == "Quantity":
                        price = (int(price_dimensions['pricePerUnit']['USD'])/int(dedicatedfactor[usagevalue]))
                        return (price)

def find_whole_word(word, string):
    """
    Checks if any word in the list exists as a whole word in the string.
    Returns True if found, else None.
    """
    for w in word:
        match = re.search(r'\b' + re.escape(w) + r'\b', string, re.IGNORECASE)
        if match is not None:
            return True

def get_ec2_spot_price(instance_type, region_code):
    """Return the highest current EC2 Spot price across availability zones."""
    history = boto3.client('ec2', region_name=region_code).describe_spot_price_history(
        InstanceTypes=[instance_type],
        ProductDescriptions=['Linux/UNIX'],
        MaxResults=1000,
    )['SpotPriceHistory']
    latest_by_az = {}
    for item in history:
        availability_zone = item['AvailabilityZone']
        current = latest_by_az.get(availability_zone)
        if current is None or item['Timestamp'] > current['Timestamp']:
            latest_by_az[availability_zone] = item
    if not latest_by_az:
        return None
    return max(float(item['SpotPrice']) for item in latest_by_az.values())


def get_description_price(description):
    """Extract a per-usage-unit price from a Flexera billing description."""
    if not isinstance(description, str):
        return None
    match = re.search(r'\$\s*([\d,]+(?:\.\d+)?)', description, re.IGNORECASE)
    if not match:
        return None

    price = float(match.group(1).replace(',', ''))
    after_price = description[match.end():]
    per_match = re.search(r'\bper\s+([\d,]+)\b', after_price, re.IGNORECASE)
    if per_match:
        quantity = float(per_match.group(1).replace(',', ''))
        if quantity:
            price /= quantity
    elif re.search(r'\bper\s+thousand\b', after_price, re.IGNORECASE):
        price /= 1_000
    elif re.search(r'\bper\s+million\b', after_price, re.IGNORECASE):
        price /= 1_000_000
    return price


def max_price_from_products(products):
    """Return the highest USD on-demand price from Pricing API products."""
    prices = []
    for product_json in products:
        product = json.loads(product_json)
        for term in product.get('terms', {}).get('OnDemand', {}).values():
            for dimension in term.get('priceDimensions', {}).values():
                amount = dimension.get('pricePerUnit', {}).get('USD')
                if amount is not None:
                    prices.append(float(amount))
    return max(prices) if prices else None


def current_price(ServiceCode, usagecode, regionCode, usagevalue, byol='Bring your own license'):
    """
    Main function to determine the current unit price for a given AWS usage line.
    Builds filters, queries AWS Pricing API, and handles special cases.
    Returns the unit price or a marker string.
    """
    service_aliases = {
        'AWLambda': 'AWSLambda',
        'AWPayment Cryptography': 'PaymentCryptography',
        'AWSSecretManager': 'AWSSecretsManager',
        'AWSStepFunctions': 'AmazonStates',
        'AWsBackup': 'AWSBackup',
        'AWSecurityHub': 'AWSSecurityHub',
        'AmazonElasticCache': 'AmazonElastiCache',
    }
    ServiceCode = service_aliases.get(ServiceCode, ServiceCode)
    region_name = 'us-east-1'
    preinstalled_software = 'NA'
    os = 'Linux'
    tenancy = "Shared"
    byol = False
    flag = ''
    # Default filter - will be overridden by specific conditions or used as fallback
    filters1 = [
        {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': usagevalue},
    ]

    if find_whole_word(["BoxUsage"], usagecode):
        filters1 = [
            {'Type': 'TERM_MATCH', 'Field': 'termType', 'Value': 'OnDemand'},
            {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': usagevalue},
            {'Type': 'TERM_MATCH', 'Field': 'tenancy', 'Value': tenancy},
            {'Type': 'TERM_MATCH', 'Field': 'operatingSystem', 'Value': os},
            {'Type': 'TERM_MATCH', 'Field': 'preInstalledSw','Value': preinstalled_software},
            {'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': regionCode},
            {'Type': 'TERM_MATCH', 'Field': 'licenseModel',
                'Value': 'Bring your own license' if byol else 'No License required'},
        ]
    elif ServiceCode == 'AmazonEC2' and find_whole_word(["SpotUsage"], usagecode):
        filters1 = [
            {'Type': 'TERM_MATCH', 'Field': 'termType', 'Value': 'Spot'},
            {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': usagevalue.replace("-SpotUsage", "")},
            {'Type': 'TERM_MATCH', 'Field': 'operatingSystem', 'Value': os},
            {'Type': 'TERM_MATCH', 'Field': 'preInstalledSw','Value': preinstalled_software},
            {'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': regionCode}
        ]
    elif ServiceCode == 'AmazonEC2' and find_whole_word(["EBS"], usagecode):
        filters1 = [            
            {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': usagevalue}            
        ]
        
    elif find_whole_word(["DedicatedUsage"], usagecode):
        filters1 = [
            {'Type': 'TERM_MATCH', 'Field': 'termType', 'Value': 'OnDemand'},
            {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': usagevalue},
            {'Type': 'TERM_MATCH', 'Field': 'tenancy', 'Value': 'Dedicated'},
            {'Type': 'TERM_MATCH', 'Field': 'operatingSystem', 'Value': os},
            {"Type": "TERM_MATCH", "Field": "preInstalledSw","Value": "NA"},
            {'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': regionCode},
        ]
    elif find_whole_word(["SnapshotUsage", "CPUCredits", "VolumeP-IOPS"], usagevalue):
        filters1 = [
            {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': usagevalue},
            {'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': regionCode},
        ]
    elif find_whole_word(["EBS"], usagecode):
        filters1 = [
            {'Type': 'TERM_MATCH', 'Field': 'productFamily', 'Value': 'Storage'},
            {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': usagevalue},
            {'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': regionCode},
        ]
        if find_whole_word(["VolumeIOUsage", "VolumeP-Throughput"], usagevalue):
            filters1.pop(0)
    elif find_whole_word(["RDS", "Multi-AZUsage", "InstanceUsage", "HeavyUsage","Storage","Mirror"], usagecode) and ServiceCode == 'AmazonRDS':
        filters1 = [
            {'Type': 'TERM_MATCH', 'Field': 'usagetype','Value': usagevalue.replace("HeavyUsage", "InstanceUsage")},
            {"Type": "TERM_MATCH", "Field": "databaseEngine", "Value": "MySQL"},
            {'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': regionCode},
        ]
        if find_whole_word(["PIOPS-Storage"], usagevalue):
            filters1.pop()
        elif usagevalue in ['UGW1-RDS:PIOPS', 'UGW1-RDS:ChargedBackupUsage', 'UGW1-RDS:Multi-AZ-PIOPS']:
            filters1.clear()
            filters1 = [{"Type": "TERM_MATCH", 'Field': "databaseEngine", "Value": "MySQL"},
                        {'Type': 'TERM_MATCH', 'Field': 'regionCode','Value': regionCode},
                        {'Type': 'TERM_MATCH', 'Field': 'usagetype','Value': usagevalue}
                        ]
        elif usagevalue in ['UGW1-InstanceUsage:db.r6i.2xl']:
            filters1.clear()
            filters1 = [{"Type": "TERM_MATCH", 'Field': "databaseEngine", "Value": "Aurora MySQL"},
                        {'Type': 'TERM_MATCH', 'Field': 'regionCode','Value': regionCode},
                        {'Type': 'TERM_MATCH', 'Field': 'usagetype','Value': usagevalue}
                        ]
        elif find_whole_word(["Mirror"], usagevalue):
            filters1 = [
            {'Type': 'TERM_MATCH', 'Field': 'usagetype','Value': usagevalue},
            {"Type": "TERM_MATCH", "Field": "databaseEngine", "Value": "Any"},
            {'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': regionCode}
        ]
    elif find_whole_word(['Aurora'], usagevalue):
        filters1 = [
            {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': usagevalue},
            {"Type": "TERM_MATCH", "Field": "databaseEngine", "Value": "Aurora MySQL" if find_whole_word(['Aurora:BackupUsage', 'ServerlessV2Usage'], usagevalue) else "Any"},
            {'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': regionCode},
        ]
    elif find_whole_word(["Fargate"], usagecode) and ServiceCode == 'AmazonECS':
        filters1 = [
            {'Type': 'TERM_MATCH', 'Field': 'usagetype','Value': usagevalue.replace("SpotUsage-", "")},
            {'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': regionCode},
        ]
    elif ServiceCode == 'AmazonS3' and not find_whole_word(["DataTransfer","In-Bytes","Out-Bytes","Requests","TimedStorage-ByteHrs","Monitoring-Automation"], usagevalue):
        filters1 = [
            {'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': regionCode.replace("global", "us-east-1")},
            #{'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': usagevalue.replace("GDA-ByteHrs", "GDA-Staging")},
            {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': usagevalue}
        ]
        if find_whole_word(["Global-Bucket-Hrs-FreeTier"], usagevalue):
            filters1.pop(0)
        elif find_whole_word(["Tier4"], usagevalue):
            filters1.append({'Type': 'TERM_MATCH', 'Field': 'groupDescription','Value': "Lifecycle Transition Requests into Intelligent-Tiering"},)
    elif ServiceCode == 'AmazonEFS':
        filters1 = [
            {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': re.sub(r'ET-SmallFiles|SmallFiles', 'ByteHrs', usagevalue).replace('UGW1-ArchiveEarlyDelete-ByteHrs', 'UGW1-ArchiveTimedStorage-ByteHrs')},
            #{'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': regionCode},
            #{'Type': 'TERM_MATCH', 'Field': 'operation', 'Value': 'Write'}
        ]
    elif (find_whole_word(["DataTransfer","In-Bytes","Out-Bytes"], usagevalue)
          and ServiceCode not in ("AmazonCloudFront", "AWSShield")):
        # Most data-transfer usage is attributed to the originating service in
        # CUR but priced through the shared AWSDataTransfer product.
        ServiceCode = "AWSDataTransfer"
        # replace AZ with xAZ but do NOT change existing xAZ occurrences
        safe_usagevalue = re.sub(r'(?<!x)AZ', 'xAZ', usagevalue)
        filters1 = [
            {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': safe_usagevalue}
        ]
    elif find_whole_word(["Resource-Operation-Count"], usagevalue) and ServiceCode == 'AWSCloudFormation':
        ServiceCode="AWSCloudFormation"
        filters1 = [
            {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': usagevalue.replace("Resource-Operation-Count", "Resource-Invocation-Count")}
        ]
    elif ServiceCode == 'AmazonSageMaker':
        instance_type_part1 = usagevalue.split(':')[0].split('-')[-1]
        instance_type_part2 = usagevalue.split(':')[-1]
        # Determine component from usagecode (e.g., Notebook, Host, Training) UGW1-Studio: KernelGateway-ml.g4dn.xlarge
        if instance_type_part1 == 'Notebk':            
            component = "Notebook" # Default
        elif instance_type_part1 == 'Host' or instance_type_part1 == 'Hst':
            component = "Hosting"
        elif instance_type_part1 == 'Train':
            component = "Training"
        elif instance_type_part1 == 'Studio':
            component = "Studio-Notebook"
        else:
            component = "Notebook" # Fallback
        
        if instance_type_part2.startswith("VolumeUsage"):
            filters1 = [
                {'Type': 'TERM_MATCH', 'Field': 'productFamily', 'Value': "Storage"},
                {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': usagevalue}
            ]
        elif instance_type_part2.startswith("Studio") or instance_type_part2.startswith("KernelGateway"):
            filters1 = [
                {'Type': 'TERM_MATCH', 'Field': 'productFamily', 'Value': "ML Instance"},
                {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': usagevalue}
            ]
        elif instance_type_part1.startswith("Host"): #UGW1-Hosting:ml.g5.24xlarge
            filters1 = [
                {'Type': 'TERM_MATCH', 'Field': 'productFamily', 'Value': "ML Instance"},
                {'Type': 'TERM_MATCH', 'Field': 'component', 'Value': component},
                {'Type': 'TERM_MATCH', 'Field': 'instanceType', 'Value': instance_type_part2 + '-Hosting'},
                {'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': regionCode}
            ]
        else:
            filters1 = [
                    {'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': regionCode},
                    {'Type': 'TERM_MATCH', 'Field': 'component', 'Value': component},
                    {'Type': 'TERM_MATCH', 'Field': 'instanceName', 'Value': instance_type_part2}
                ]
    elif ServiceCode == "CodeBuild":
        filters1 = [
            {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': usagevalue},
            {'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': regionCode},
        ]
    elif find_whole_word(["AmazonElastiCache",'AmazonElasticCache'], ServiceCode):
        ServiceCode='AmazonElastiCache'
        filters1 = [
            {'Type': 'TERM_MATCH', 'Field': 'productFamily', 'Value': "Cache Instance"},
            {'Type': 'TERM_MATCH', 'Field': 'instanceType', 'Value': usagevalue.split('-')[-1].split(':')[-1]},
            {'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': regionCode},
            {"Type": "TERM_MATCH", "Field": "cacheEngine","Value": "Redis"}
        ]
    elif ServiceCode == 'AWSGlobalAccelerator':
        fromloc = usagevalue.split('-')[0]
        if fromloc != 'Global' or usagevalue.split('-')[-1] == 'fee':
            filters1 = [
            {"Type": "TERM_MATCH", "Field": "usagetype","Value": usagevalue}
        ]
        else:
            filters1 = [
                {"Type": "TERM_MATCH", "Field": "usagetype","Value": usagevalue},
                {"Type": "TERM_MATCH", "Field": "dominantnondominant","Value": "Dominant"},
                {"Type": "TERM_MATCH", "Field": "fromLocation","Value": fromloc}   
            ]
    elif ServiceCode == 'AmazonInspector':
        filters1 = [
            {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': "network-assessments"},
            {'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': 'us-east-1'},
        ]
    elif ServiceCode =='AWSQueueService':
        filters1 = [
            # The usagetype prefix (USW1-, EU-, ...) already identifies the region; a regionCode filter
            # of us-east-1 would contradict it and return nothing.
            {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': usagevalue.replace("FIFO", "Standard")},
        ] 
    elif ServiceCode in['AWSSecurityHub','AWSecurityHub']:
        ServiceCode == 'AWSSecurityHub'
        filters1 = [
            {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': usagevalue},
            #{'Type': 'TERM_MATCH', 'Field': 'resourceType', 'Value': 'ShieldProtectionEIP'}
        ]
    elif ServiceCode in ['AmazonCloudSearch','AmazonOpenSearchService','Amazon Open Search Service'] :
        ServiceCode='AmazonES'
        filters1 = [
            {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': usagevalue},
            {'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': regionCode},
        ]
    elif find_whole_word(["Hardened","SoftwareUsage"], usagevalue) or find_whole_word(["CIHardened","Hardened"], ServiceCode):
        print(f'Amazon Marketplace service: {ServiceCode}')
        # Extract instance type from usagevalue (e.g., "SoftwareUsage:c6i.2xlarge" -> "c6i.2xlarge")
        instance_type = usagevalue.split(':')[-1] #if ':' in usagevalue else 'c5.large'
        ec2, fee, total = marketplace.get_marketplace_ami_total_hourly(product_title_contains=ServiceCode, instance_type=instance_type, location="US East (N. Virginia)")
        print(f'EC2 price: {ec2}, Marketplace fee: {fee}, Total: {total} for ServiceCode: {ServiceCode} with usagevalue: {usagevalue}')
        if total is not None:
            print(f'Price for {ServiceCode} {usagevalue} is EC2: {ec2}, Marketplace Fee: {fee}, Total: {total}')
            return total
        elif ec2 is not None:
            # Marketplace fee not found, but EC2 price is available, add 0.02 as estimated fee
            estimated_total = float(ec2) + 0.02
            print(f'Marketplace fee not found for {ServiceCode}. Using EC2 price {ec2} + 0.02 estimated fee = {estimated_total}')
            return estimated_total
        else:
            # Fallback filter if marketplace lookup fails
            filters1 = [
                {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': usagevalue},
                {'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': regionCode},
            ]
    elif ServiceCode in ["AmazonEKS"]:
        
        # USE1-AmazonEKS-Hours:extendedSupport = USE1-AmazonEKS-Hours:extendedSupport + USE1-AmazonEKS-Hours:perCluster (.50+.10)
        if find_whole_word(["extendedSupport"], usagevalue):
            filters1 = [
                {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': "USE1-AmazonEKS-Hours:perCluster"},
                {'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': regionCode}
            ]
        filters1 = [
            {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': usagevalue},
            {'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': regionCode}
        ]
    elif ServiceCode in ["AWSELB"]:
        filters1 = [
            {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': usagevalue},
            {'Type': 'TERM_MATCH', 'Field': 'productFamily', 'Value': 'Load Balancer-Application'},
            {'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': regionCode}
        ]
    else:
        filters1 = [
            {'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': usagevalue},
        ]

    try:
        #print(filters1)
        if ServiceCode == "AmazonPinpoint":
            return(0.03)
        # Check for numeric ServiceCodes, which usually indicate a Marketplace product.
        
        elif ServiceCode.startswith(tuple(str(i) for i in range(10))) :
            print(f'Skipping Amazon Marketplace service: {ServiceCode}')
            return('MarketplaceProduct')
        # Check if ServiceCode contains spaces/special characters (indicates marketplace product name)
        elif not all(c.isalnum() for c in ServiceCode):
            print(f'Skipping marketplace product: {ServiceCode}')
            return('MarketplaceProduct')
        elif ServiceCode in ["ComputeSavingsPlans","EC2InstanceSavingsPlans","MachineLearningSavingsPlans"]:
            return('SavingsPlans')
        elif ServiceCode == 'AmazonEC2' and find_whole_word(["SpotUsage"], usagecode):
            # EC2 Spot prices are not available from the AWS Pricing API.
            match = re.search(r'SpotUsage:([^\s]+)$', usagevalue, re.IGNORECASE)
            if not match:
                print(f'Cannot extract instance type from EC2 Spot usage: {usagevalue}')
                return None
            instance_type = match.group(1)
            try:
                spot = get_ec2_spot_price(instance_type, regionCode or region_name)
                if spot is not None:
                    print(f'Spot price for {instance_type} in {regionCode}: {spot}')
                    return spot
                print(f'No spot price history for {instance_type} in {regionCode}')
            except Exception as e:
                print(f'Error fetching spot price for {instance_type}: {e}')
        pricing_client = boto3.client('pricing', region_name=region_name)
        response = pricing_client.get_products(ServiceCode=ServiceCode, Filters=filters1)
        found_price = None
        if find_whole_word(["HeavyUsage"], usagecode) and ServiceCode == 'AmazonRDS':
            found_price = rdsheavyusuage(ServiceCode, filters1, region_name)
        elif find_whole_word(["SpotUsage"], usagecode) and ServiceCode == 'AmazonECS':
            api_price = max_price_from_products(response['PriceList'])
            if api_price is not None:
                print(f'Found SpotUsage for {ServiceCode} {usagecode}')
                found_price = (api_price / 100) * 30
        else:
            found_price = max_price_from_products(response['PriceList'])
        if found_price is not None:
            if flag == 'Marketplace':
                found_price = float(found_price) + 0.005
                print(f'Note: {ServiceCode} {usagevalue} is a Marketplace product. The price {found_price} has .005 Cents added to account for the Marketplace fee.')
            return found_price
        if not found_price:
            # Try again with region set to 'us-east-1' as a fallback
            print(f"Price not found for {ServiceCode} {usagevalue} in {regionCode}. Retrying with region: us-east-1.")
            fallback_filters = []
            region_found = False
            for f in filters1:
                if f.get('Field') == 'regionCode':
                    fallback_filters.append({'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': 'us-east-1'})
                    region_found = True
                else:
                    fallback_filters.append(f)
            if not region_found:
                fallback_filters.append({'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': 'us-east-1'})
            try:
                response = pricing_client.get_products(ServiceCode=ServiceCode, Filters=fallback_filters)
                fallback_price = max_price_from_products(response['PriceList'])
                if fallback_price is not None:
                    return fallback_price
            except Exception as e:
                print(f"Error during us-east-1 fallback: {e}")
        # If no price is found, and it's a gov region, try searching in other US regions.
        if not found_price and regionCode.startswith("us-gov"):
            us_regions_to_check = ['us-east-1', 'us-east-2', 'us-west-1', 'us-west-2']
            # Create a new list of filters, excluding the original regionCode filter.
            new_filters = [f for f in filters1 if f.get('Field') != 'regionCode']
            new_filters = [f for f in filters1 if f.get('Field') not in ['regionCode', 'usagetype']]

            # Create a generic usage type by removing the regional prefix (e.g., UGE1-)
            generic_usagevalue_parts = usagevalue.split('-', 1)
            generic_usagevalue = usagevalue
            if len(generic_usagevalue_parts) > 1:
                generic_usagevalue = generic_usagevalue_parts[1]
            generic_usagevalue = generic_usagevalue_parts[1] if len(generic_usagevalue_parts) > 1 else usagevalue
            
            # The pricing API doesn't support wildcards in usagetype filters.
            # We will have to rely on the other filters being specific enough.
            new_filters.append({'Type': 'TERM_MATCH', 'Field': 'usagetype', 'Value': generic_usagevalue})
            
            for new_region in us_regions_to_check:
                #print(f'Price not found in {regionCode}. Trying with region: {new_region} for ServiceCode: {ServiceCode} and usagevalue: {usagevalue}')
                #print(f'Price not found in {regionCode}. Trying with region: {new_region} for ServiceCode: {ServiceCode} and generic usagevalue: {generic_usagevalue}')
                region_filter = {'Type': 'TERM_MATCH', 'Field': 'regionCode', 'Value': new_region}
                filters_with_new_region = new_filters + [region_filter]
                filters_with_new_region = new_filters + [region_filter] # This creates a copy
                #print(filters_with_new_region)
                response = pricing_client.get_products(ServiceCode=ServiceCode, Filters=filters_with_new_region)
                region_price = max_price_from_products(response['PriceList'])
                if region_price is not None:
                    return region_price
        if not found_price:
            print(f'Found price for {ServiceCode} {usagevalue} in {regionCode} is {found_price}')
            print(filters1)
    except Exception as e:
        print(e)
        pass

if __name__ == "__main__":
    default_filename = 'sheet321.xlsx'
    filename = input(f"Please enter full filename path (press Enter to use default: {default_filename}): ").strip()
    if not filename:
        filename = default_filename
    #filename = 'MonthlyUsageReport-Multipleaccounts-scrubbed.xlsx'
    wb = load_workbook(filename)
    ws = wb.active

    max_row = ws.max_row
    headers = {cell.value: cell.column for cell in ws[1] if cell.value is not None}
    unit_price_col_idx = headers.get('UnitPrice')
    if unit_price_col_idx is None:
        unit_price_col_idx = ws.max_column + 1
        ws.cell(row=1, column=unit_price_col_idx).value = "UnitPrice"
        headers['UnitPrice'] = unit_price_col_idx
    else:
        unit_price_col_idx = int(unit_price_col_idx)

    required_headers = ['Line Item Product Code', 'Line Item Usage Type', 'Product Region']
    missing_headers = [header for header in required_headers if header not in headers]
    if missing_headers:
        raise ValueError(f"Missing required Excel columns: {', '.join(missing_headers)}")

    description_col_idx = headers.get('Description')
    wb.save(filename)

    for row_number in range(2, max_row + 1):
        try:
            ServiceCode = ws.cell(row=row_number, column=headers['Line Item Product Code']).value
            usagevalue = ws.cell(row=row_number, column=headers['Line Item Usage Type']).value
            regionCode = ws.cell(row=row_number, column=headers['Product Region']).value
            description = (ws.cell(row=row_number, column=description_col_idx).value
                           if description_col_idx is not None else None)

            if (ServiceCode is None or usagevalue is None or regionCode is None
                    or not str(regionCode).strip()):
                print(f'Skipping row {row_number} - Missing required fields')
                continue

            description_price = get_description_price(description)
            if description_price is not None:
                unitprice = description_price
                print(f'Using description price for {ServiceCode} {usagevalue}: {unitprice}')
            else:
                usagecode = str(usagevalue).split(':')[0]
                print(f'Fetching price for Service {ServiceCode} with Usage Type {usagevalue} in Region {regionCode}')
                unitprice = current_price(str(ServiceCode), usagecode, str(regionCode), str(usagevalue))

            try:
                unitprice = float(unitprice)
            except (ValueError, TypeError):
                pass
            ws.cell(row=row_number, column=unit_price_col_idx).value = unitprice
            if unitprice is not None:
                print(f'Unit Price for Service {ServiceCode} {usagevalue} is {unitprice}')
        except Exception as e:
            print(f'Error processing row {row_number}: {str(e)}')
    wb.save(filename)
