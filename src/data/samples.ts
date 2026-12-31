export interface SampleDataset {
  id: string;
  name: string;
  description: string;
  currencySymbol: string;
  rawText?: string;
  assetUrl?: string;
}

export const ATTACHED_TRACKER_URL = '/assets/aistudio/Master_Unit_Tracker_-_Name_Transfer_8e36e6c2';

export const SAMPLE_DATASETS: SampleDataset[] = [
  {
    id: 'unit-tracker-attached',
    name: 'Master Unit Tracker (Attached File)',
    description: '23 property units with Light, MNGL Gas, Tax, Share Certificate & billing data',
    currencySymbol: '₹',
    assetUrl: ATTACHED_TRACKER_URL,
  },
  {
    id: 'sales-pipeline-q4',
    name: 'Q4 Sales Pipeline',
    description: 'Deal stages, reps, regions, and revenue with intentional messy formatting',
    currencySymbol: '$',
    rawText: `Q4 REGIONAL SALES PIPELINE
Deal tracking across Enterprise and Mid-Market accounts
Deal ID,Account Name,Region,Owner,Stage,Deal Value,Weighted Value,Close Date,Contact Email,Status
DL-101,Northstar Logistics ,North America,maya patel,Negotiation ,85000.00,68000,15/11/2026,ops@northstar.io,In Progress
DL-102,Helios  Energy,EMEA,David Chen,Closed Won,120000,120000,02/11/2026,finance@helios.eu,Done
DL-103,Verve Retail Group,APAC,Priya Nair,Proposal,42000,21000,28/11/2026,verve-invalid-email,Pending 
DL-104,Kestrel Aviation,North America,Maya Patel,Closed Won,95000,95000,09/11/2026,ar@kestrel.com,Complete
DL-105,Boreal Cloud,EMEA,david chen,Discovery,38000,#REF!,04/12/2026,team@boreal.co,Pending
DL-106,Solstice Health,North America,Elena Gomez,Negotiation,64000,48000,19/11/2026,billing@solstice.org,In Progress
DL-107,Harborview Mfg,APAC,Priya Nair,Closed Won,78000,78000,12/11/2026,ap@harborview.sg,Done
DL-108,Cobalt Robotics,EMEA,David Chen,Proposal,54000,27000,22/12/2026,hello@cobalt.de,In Progress
TOTAL,,,,,,#REF!,,,`,
  },
  {
    id: 'monthly-expenses',
    name: 'Monthly Operations Expense Log',
    description: 'Department spending, budget vs actuals, and approval status',
    currencySymbol: '$',
    rawText: `OPERATIONS EXPENSE TRACKER - Q4
Consolidated vendor invoices and departmental budget reconciliation
Invoice Date,Vendor,Department,Category,Budget Amount,Actual Spend,Payment Status,Receipt URL
03/10/2026,CloudScale Inc ,Engineering,Infrastructure,12000,13450,Paid,cloudscale.io/inv/9921
08/10/2026,Metro Office Co,Operations,Facilities,6500,6200,Paid,https://metrooffice.com/r/441
14/10/2026,Brightline  Media,Marketing,Advertising,9000,8850,Pending ,https://brightline.co/inv/102
19/10/2026,Swift Courier,Operations,Logistics,4200,4780,Paid,swiftcourier.com/bill/88
24/10/2026,Apex Security,Engineering,Compliance,5500,5500,In Progress,https://apexsec.io/inv/312
29/10/2026,Verdant Catering,People,Events,3000,2650,Paid,https://verdant.com/inv/704
05/11/2026,DataPulse BI,Product,Software,7800,7800,Paid,https://datapulse.io/inv/55
12/11/2026,Northgate Legal,Operations,Legal,8000,9200,Pending,https://northgate.law/inv/19
18/11/2026,Pulse Recruiting,People,Hiring,6000,5400,Paid,https://pulserecruiting.co/inv/808
TOTAL,,,,62000,63830,,`,
  },
];
