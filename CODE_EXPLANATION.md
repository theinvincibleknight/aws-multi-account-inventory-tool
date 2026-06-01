# Code Explanation — lambda_function.py

This document explains how `lambda_function.py` works, block by block.

---

## 1. Imports and Configuration

```python
import boto3
from openpyxl import Workbook
from datetime import datetime
import logging
import os
import io
```

- `boto3` — AWS SDK (included in Lambda runtime)
- `openpyxl` — Excel file generation (provided via Lambda Layer)
- `datetime`, `logging`, `os`, `io` — Python standard library

```python
S3_BUCKET = os.environ.get('S3_BUCKET', 'aws-artifact-collector')
```

S3 bucket name from environment variable, defaults to `aws-artifact-collector`.

---

## 2. Account Definitions

```python
ACCOUNTS = {
    'dev': {
        'role_arn': 'arn:aws:iam::111111111111:role/inventory-readonly-role',
    },
    'uat': { ... },
    'prod': { ... },
}
```

Each entry maps an environment name to the IAM role ARN in that target account. The Lambda assumes this role to get temporary read-only credentials. To add a new account, just add a new entry with its role ARN.

---

## 3. Helper Functions

### `safe_dt(dt_value)`
Converts datetime objects to strings safely. Handles None, timezone-aware datetimes, and already-string values. Prevents serialization errors in Excel output.

### `get_account_session(ssm_client, account_config)`
Creates a boto3 session for a target account using STS AssumeRole:

```python
sts = boto3.client('sts')
response = sts.assume_role(
    RoleArn=role_arn,
    RoleSessionName='inventory-collector',
    DurationSeconds=3600
)
credentials = response['Credentials']
return boto3.Session(
    aws_access_key_id=credentials['AccessKeyId'],
    aws_secret_access_key=credentials['SecretAccessKey'],
    aws_session_token=credentials['SessionToken']
)
```

This calls `sts:AssumeRole` on the target account's `inventory-readonly-role`, gets back temporary credentials (valid for 1 hour), and creates a session with those credentials. No long-lived access keys involved.

### `get_account_info(session)`
Gets the AWS account ID (via `sts:GetCallerIdentity`) and account alias (via `iam:ListAccountAliases`). The alias is used in the Excel filename.

### `get_regions(session)`
Calls `ec2.describe_regions()` to get all enabled regions. All fetchers iterate over these.

---

## 4. Service Fetcher Functions (~40 functions)

All follow the same pattern:

```python
def fetch_<service>(session, regions):
    items = []
    sn = 1
    for region in regions:
        try:
            client = session.client('<service>', region_name=region)
            # Call AWS API (with pagination if needed)
            for resource in response:
                items.append({
                    'Sr. No': sn,
                    'Field1': resource['Field1'],
                    'Region': region
                })
                sn += 1
        except Exception as e:
            logger.error(f"<Service> error in {region}: {e}")
    return items
```

Key points:
- Each function uses the assumed-role session (temporary credentials)
- Iterates all regions to collect resources globally
- Errors in one region don't stop collection in others
- Serial numbers provide row numbering in Excel

### Global services (no region loop)
- `fetch_s3()` — S3 list_buckets is global
- `fetch_route53()` — Route53 is global
- `fetch_cloudfront()` — CloudFront is global
- `fetch_iam()` — IAM is global

### Multi-return fetchers
- `fetch_ecs()` → `(clusters, services)`
- `fetch_glue()` → `(databases, jobs)`
- `fetch_cognito()` → `(user_pools, identity_pools)`
- `fetch_iam()` → `(users, roles, policies)`

---

## 5. Inventory Collection Orchestrator

### `collect_inventory(session)`

Calls all fetcher functions and returns a dictionary:
- Keys = Excel sheet names (e.g., `'EC2_Instances'`)
- Values = lists of dicts (each dict = one row)

Fetchers are called in groups: Compute → Storage → Database → Networking → Management → Security → App Integration → Analytics → Governance → IAM.

---

## 6. Excel Export

### `export_to_excel_buffer(data_dict)`

Generates an Excel file in memory using openpyxl directly:

```python
wb = Workbook()
wb.remove(wb.active)  # Remove default empty sheet

for sheet_name, data in data_dict.items():
    if data:
        ws = wb.create_sheet(title=sheet_name[:31])
        headers = list(data[0].keys())
        ws.append(headers)
        for row in data:
            ws.append([row.get(h, '') for h in headers])

buffer = io.BytesIO()
wb.save(buffer)
buffer.seek(0)
return buffer
```

- Creates one sheet per service
- Sheet names truncated to 31 chars (Excel limit)
- Empty services are skipped
- Output is an in-memory BytesIO buffer (no disk I/O)

### `upload_to_s3(buffer, bucket, s3_key)`

Uploads the Excel buffer to S3 with the correct MIME type.

---

## 7. Lambda Handler

### `lambda_handler(event, context)`

Entry point invoked by AWS Lambda.

**Step 1 — Parse input:**
```python
envs = event.get('environments', list(ACCOUNTS.keys()))
```
- `{"environments": ["dev"]}` → processes only dev
- No payload → processes all accounts (may timeout)

**Step 2 — Loop through environments:**
```python
for env in envs:
    session = get_account_session(None, ACCOUNTS[env])  # AssumeRole
    data = collect_inventory(session)                     # Fetch everything
    buffer = export_to_excel_buffer(data)                 # Generate Excel
    upload_to_s3(buffer, bucket, s3_key)                  # Upload to S3
```

**Step 3 — Return results:**
```python
return {
    'statusCode': 200,
    'body': {
        'dev': {'status': 'success', 's3_path': '...', 'total_resources': 1234}
    }
}
```

---

## 8. Cross-Account Access Flow

```
Lambda (Central Account: 471112573018)
  │
  ├─ sts:AssumeRole → arn:aws:iam::111111111111:role/inventory-readonly-role
  │     ↓
  │   Returns temporary credentials (1 hour TTL)
  │     ↓
  │   Creates boto3 Session with temp creds
  │     ↓
  │   Calls ReadOnly APIs (describe_instances, list_buckets, etc.)
  │
  └─ s3:PutObject → s3://aws-artifact-collector/inventory/...
```

The trust policy on `inventory-readonly-role` in each target account allows the central account to assume it:

```json
{
  "Principal": {
    "AWS": "arn:aws:iam::471112573018:root"
  },
  "Action": "sts:AssumeRole"
}
```

The Lambda execution role in the central account has permission to call `sts:AssumeRole` on those target roles.

---

## 9. Execution Summary

```
1. EventBridge triggers Lambda with {"environments": ["dev"]}
2. Lambda calls sts:AssumeRole for dev account's role
3. Gets temporary credentials (no stored secrets)
4. Fetches 40+ services across all regions using temp creds
5. Generates Excel with one sheet per service (openpyxl)
6. Uploads to s3://aws-artifact-collector/inventory/YYYY/MM/file.xlsx
7. Returns summary with resource count
```

No access keys, no SSM parameters, no secrets rotation. AWS handles credential expiry automatically.
