# Compliance Risk Assessment API

A simple HTTP API that generates Excel-based compliance risk assessment files from JSON input.

## Requirements

- Node.js >= 18.0.0
- npm

## Installation

```bash
npm install
```

## Running Locally

### Development mode (with TypeScript)
```bash
npm run dev
```

### Production mode
```bash
npm run build
npm start
```

The server starts on port 3000 by default (or `PORT` environment variable).

## API Endpoints

### Health Check
```
GET /health
```
Returns server status.

### Generate Risk Assessment
```
POST /generate-risk-assessment
Content-Type: application/json
```

Accepts a JSON payload and returns an Excel file.

**Response:**
- Content-Type: `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`
- Content-Disposition: `attachment; filename="Risk_Assessment_<project_id>.xlsx"`

## Example Usage

```bash
# Start the server
npm run dev

# In another terminal, send a request
curl -X POST http://localhost:3000/generate-risk-assessment \
  -H "Content-Type: application/json" \
  -d @sample_input.json \
  -o risk_assessment_output.xlsx
```

## Input JSON Structure

The API accepts JSON in the following format:

```json
[
  {
    "output": {
      "documents": {
        "project": {
          "project_id": "PROJECT-001",
          "project_name": "My Project",
          "project_manager": "John Doe",
          "assessment_date": "2024-01-01"
        },
        "risk_rows": [
          {
            "ref_id": "R-01",
            "topic": "Risk Topic",
            "risk": "Risk description",
            "control_environment": "Control environment description",
            "control_activities": "Control activities description",
            "pre_mitigation": {
              "severity": "Undesirable",
              "likelihood": "Possible",
              "risk_level": "HIGH"
            },
            "mitigations_warnings_remedies": "Mitigation steps",
            "information_and_communications": "Communication plan",
            "controls_present": "No",
            "post_mitigation": {
              "severity": "Tolerable",
              "likelihood": "Improbable",
              "risk_level": "MEDIUM"
            },
            "acceptable_to_proceed": "Yes",
            "comments_and_notes": "Additional notes"
          }
        ]
      }
    }
  }
]
```

### Valid Values

**Severity:** `Acceptable`, `Tolerable`, `Undesirable`, `Intolerable`

**Likelihood:** `Improbable`, `Possible`, `Probable`

**Controls Present / Acceptable to Proceed:** `Yes`, `No`

## Deploying to Render

1. Create a new Web Service on Render
2. Connect your Git repository
3. Set the following:
   - **Build Command:** `npm install && npm run build`
   - **Start Command:** `npm start`
   - **Environment:** Node
4. Deploy

## Project Structure

```
├── src/
│   ├── generate.ts    # Core Excel generation logic
│   └── server.ts      # Express HTTP server
├── dist/              # Compiled JavaScript (after build)
├── package.json
├── tsconfig.json
├── sample_input.json  # Sample input for testing
└── IC-Simple-Compliance-Risk-Assessment-Template-Example_Google_Sheets (1).xlsx  # Template
```
