# AWS Multi-Account Inventory Lambda

Lambda function that fetches inventory from multiple AWS accounts using cross-account IAM role assumption, generates Excel reports (single file, multiple sheets), and stores them in S3.

**No access keys. No secrets to rotate.** Uses `sts:AssumeRole` for secure cross-account access with temporary credentials.

## Architecture

```mermaid
graph LR
    subgraph Central Account - 471112573018
        Lambda["Lambda Function<br/>(Python 3.11)"]
        S3[("S3 Bucket<br/>aws-artifact-collector")]
        EB["EventBridge Schedule"]
        Layer["Lambda Layer<br/>(openpyxl)"]
    end

    subgraph Target Accounts
        DEV["Dev - 111111111111<br/>inventory-readonly-role"]
        UAT["UAT - 222222222222<br/>inventory-readonly-role"]
        PROD["Prod - 333333333333<br/>inventory-readonly-role"]
        OLDPROD["Old Prod - 444444444444<br/>inventory-readonly-role"]
        NET["Network - 555555555555<br/>inventory-readonly-role"]
        SS["Shared Service - 666666666666<br/>inventory-readonly-role"]
    end

    EB -- "Trigger" --> Lambda
    Layer -- "Attached" --> Lambda
    Lambda -- "sts:AssumeRole" --> DEV
    Lambda -- "sts:AssumeRole" --> UAT
    Lambda -- "sts:AssumeRole" --> PROD
    Lambda -- "sts:AssumeRole" --> OLDPROD
    Lambda -- "sts:AssumeRole" --> NET
    Lambda -- "sts:AssumeRole" --> SS
    Lambda -- "Upload Excel" --> S3
```

### Execution Flow

```mermaid
flowchart TD
    A["Lambda Invoked<br/>{'environments': ['dev']}"] --> B["sts:AssumeRole<br/>arn:aws:iam::111111111111:role/inventory-readonly-role"]
    B --> C["Get temporary credentials<br/>(AccessKeyId, SecretAccessKey, SessionToken)"]
    C --> D["Create boto3 Session with temp creds"]
    D --> E["Get All Enabled Regions"]
    E --> F["Fetch 40+ AWS Services across all regions"]
    F --> G["Generate Excel file in memory<br/>(one sheet per service)"]
    G --> H["Upload to S3<br/>inventory/2026/05/AcctName_dev_20260526.xlsx"]
```

## Setup

### Step 1: Create IAM Role in Each Target Account

Run this in each target account (dev, uat, prod, etc.). Replace `9876543210` with your central account ID.

**Create the trust policy file:**

```bash
cat > trust-policy.json << 'EOF'
{
  "Version": "2012-10-17",
  "Statement": [
    {
      "Effect": "Allow",
      "Principal": {
        "AWS": "arn:aws:iam::9876543210:root"
      },
      "Action": "sts:AssumeRole"
    }
  ]
}
EOF
```

**Create the role and attach ReadOnlyAccess:**

```bash
aws iam create-role \
  --role-name inventory-readonly-role \
  --assume-role-policy-document file://trust-policy.json

aws iam attach-role-policy \
  --role-name inventory-readonly-role \
  --policy-arn arn:aws:iam::aws:policy/ReadOnlyAccess
```

Repeat in each target account. The role name must be `inventory-readonly-role` in all accounts (or update `ACCOUNTS` dict in the code).

### Step 2: Create S3 Bucket

- Go to **S3 Console** → Create bucket
- Bucket name: `aws-artifact-collector`

### Step 3: Create Lambda Layer (one-time, from CloudShell)

Open **AWS CloudShell** and run:

```bash
mkdir -p python && pip install openpyxl --no-deps -t python/ --quiet && pip install et-xmlfile -t python/ --quiet && zip -r openpyxl-layer.zip python/ && aws lambda publish-layer-version --layer-name openpyxl --zip-file fileb://openpyxl-layer.zip --compatible-runtimes python3.11 python3.12 --region ap-south-1
```

### Step 4: Create Lambda Function

1. Go to **Lambda Console** → Create function → **Author from scratch**
2. Configure:

   | Setting       | Value                     |
   |---------------|---------------------------|
   | Function name | aws-inventory-collector   |
   | Runtime       | Python 3.11               |
   | Architecture  | x86_64                    |

3. Click **Create function**
4. Under **Code** tab → paste the entire contents of `lambda_function.py` → click **Deploy**
5. Under **Configuration** → **General configuration** → Edit:
   - Timeout: **15 min**
   - Memory: **512 MB**
6. Under **Configuration** → **Environment variables** → Add:
   - `S3_BUCKET` = `aws-artifact-collector`
7. Under **Code** tab → scroll to **Layers** → Add a layer → **Custom layers** → select `openpyxl` → Add

### Step 5: Lambda IAM Role (Inline Policy)

1. Go to **Configuration** → **Permissions** → click the Role name
2. **Add permissions** → **Create inline policy** → JSON tab:

```json
{
  "Version": "2012-10-17",
  "Statement": [
    {
      "Sid": "AssumeRoleInTargetAccounts",
      "Effect": "Allow",
      "Action": "sts:AssumeRole",
      "Resource": [
        "arn:aws:iam::111111111111:role/inventory-readonly-role",
        "arn:aws:iam::222222222222:role/inventory-readonly-role",
        "arn:aws:iam::333333333333:role/inventory-readonly-role",
        "arn:aws:iam::444444444444:role/inventory-readonly-role",
        "arn:aws:iam::555555555555:role/inventory-readonly-role",
        "arn:aws:iam::666666666666:role/inventory-readonly-role"
      ]
    },
    {
      "Sid": "S3UploadReports",
      "Effect": "Allow",
      "Action": "s3:PutObject",
      "Resource": "arn:aws:s3:::aws-artifact-collector/*"
    }
  ]
}
```

Replace account IDs with your actual ones. Name it `inventory-lambda-policy` → Create.

## Invoke

### Manual (from Lambda Console)

Go to **Test** tab → Create test event:

```json
{"environments": ["dev"]}
```

Click **Test**. Repeat for each environment:
- `{"environments": ["uat"]}`
- `{"environments": ["prod"]}`

Invoke one environment at a time to stay within the 15-minute timeout.

### Scheduled (EventBridge)

Go to **EventBridge** → Schedules → Create schedule:

| Schedule | Cron Expression | Target | Input |
|----------|----------------|--------|-------|
| inventory-dev | `cron(0 6 1 * ? *)` | aws-inventory-collector | `{"environments": ["dev"]}` |
| inventory-uat | `cron(5 6 1 * ? *)` | aws-inventory-collector | `{"environments": ["uat"]}` |
| inventory-prod | `cron(10 6 1 * ? *)` | aws-inventory-collector | `{"environments": ["prod"]}` |

This runs monthly on the 1st at 6:00/6:05/6:10 AM UTC.

## S3 Output

```
s3://aws-artifact-collector/
  inventory/
    2026/
      05/
        production_dev_20260501_060000.xlsx
        staging_uat_20260501_060500.xlsx
        myaccount_prod_20260501_061000.xlsx
      06/
        ...
```

Each Excel file contains 40+ sheets (one per service):

| Category | Sheets |
|----------|--------|
| Compute | EC2_Instances, EBS_Volumes, ECS_Clusters, ECS_Services, ECR_Repositories, Lambda |
| Storage | S3, EFS |
| Database | RDS, DynamoDB, ElastiCache, OpenSearch |
| Networking | VPC, Subnets, Security_Groups, Load_Balancers, Elastic_IPs, NAT_Gateways, Internet_Gateways, Transit_Gateways, Route53, CloudFront, API_Gateway |
| Management | CloudFormation, CloudTrail, CloudWatch_Alarms, CloudWatch_LogGroups, EventBridge |
| Security | KMS_Keys, Secrets_Manager, ACM_Certificates, WAF_WebACLs |
| App Integration | SNS_Topics, SQS_Queues, Step_Functions |
| Analytics | Glue_Databases, Glue_Jobs, Kinesis, Redshift, SageMaker |
| Governance | Cognito_UserPools, Cognito_IdentityPools, Config_Rules, SSM_Parameters, Backup_Plans |
| IAM | IAM_Users, IAM_Roles, IAM_Policies |

## Adding New Accounts

1. In the new target account, create the role:
   ```bash
   aws iam create-role --role-name inventory-readonly-role --assume-role-policy-document file://trust-policy.json
   aws iam attach-role-policy --role-name inventory-readonly-role --policy-arn arn:aws:iam::aws:policy/ReadOnlyAccess
   ```

2. In `lambda_function.py`, add to `ACCOUNTS` dict:
   ```python
   'newaccount': {
       'role_arn': 'arn:aws:iam::777777777777:role/inventory-readonly-role',
   },
   ```

3. Update the Lambda inline policy to include the new role ARN in the `Resource` array.

4. Deploy the updated code and create an EventBridge schedule for it.

## Project Files

```
├── lambda_function.py   # Paste into Lambda console code editor
├── README.md            # This setup guide
├── CODE_EXPLANATION.md  # Detailed code walkthrough
└── LICENSE
```

## Troubleshooting

| Error | Cause | Fix |
|-------|-------|-----|
| `No module named 'openpyxl'` | Layer not attached | Add the `openpyxl` layer to the function |
| `AccessDenied` on AssumeRole | Trust policy missing or wrong account ID | Check trust policy in target account allows your central account |
| `AccessDenied` on PutObject | Missing S3 permission in Lambda role | Add `s3:PutObject` for the bucket in inline policy |
| `Task timed out` | Large account with many resources | Invoke one env at a time; increase memory to 1024 MB |
| `is not authorized to perform: sts:AssumeRole` | Lambda role missing AssumeRole permission | Add the target role ARN to the inline policy Resource array |
