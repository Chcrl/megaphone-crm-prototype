import fs from 'fs';
import path from 'path';

const dbPath = path.join(process.cwd(), 'Customer Database.xlsx');
import xlsx from 'xlsx';

const workbook = xlsx.readFile(dbPath);
const sheetName = workbook.SheetNames[0];
const worksheet = workbook.Sheets[sheetName];
const data = xlsx.utils.sheet_to_json(worksheet);

const accountsContent = `
export type RawAccount = {
    HCP_ID: number;
    HCP_Name: string;
    NPI_Number: number;
    HCP_Title: string;
    HCP_Type: string;
    HCP_Specialty_Primary: string;
    HCP_Status: string;
    "HCP_Market Decile": number;
    Consent_Engage: string;
    Top_Acct_Flag: "Y" | "N";
    Primary_Location_ID: number;
    Address_line: string;
    City_name: string;
    State_code: string;
    MedX_volume_Jan25: number;
    MedX_volume_Feb25: number;
    MedX_volume_Mar25: number;
    MedX_volume_Apr25: number;
    MedX_volume_May25: number;
    MedX_volume_Jun25: number;
    MedX_volume_Jul25: number;
    MedX_volume_Aug25: number;
    MedX_volume_Sep25: number;
    MedX_volume_Oct25: number;
    MedX_volume_Nov25: number;
    MedX_volume_Dec25: number;
    MedX_volume_Jan26: number;
    MedX_volume_Feb26: number;
    MedX_vol_2025: number;
    MedX_Vol_25_average: number;
    MedX_Vol_L3M_avg: number;
    Basket_volume_Jan25: number;
    Basket_volume_Feb25: number;
    Basket_volume_Mar25: number;
    Basket_volume_Apr25: number;
    Basket_volume_May25: number;
    Basket_volume_Jun25: number;
    Basket_volume_Jul25: number;
    Basket_volume_Aug25: number;
    Basket_volume_Sep25: number;
    Basket_volume_Oct25: number;
    Basket_volume_Nov25: number;
    Basket_volume_Dec25: number;
    Basket_volume_Jan26: number;
    Basket_volume_Feb26: number;
    Patient_share_Commercial: number;
    Patient_share_Medicare: number;
    Patient_share_Medicaid: number;
    Average_grosstonet: number;
    First_fill_rate: number;
    Persistency_rate: number;
    CONDITION_diagnosis_rate: number;
};

export const rawAccountsDb: RawAccount[] = ${JSON.stringify(data, null, 4)};
`;

const mockDataPath = path.join(process.cwd(), 'src/lib/mock-data.ts');
let mockDataContent = fs.readFileSync(mockDataPath, 'utf8');

if (!mockDataContent.includes('export const rawAccountsDb')) {
    mockDataContent += accountsContent;
    fs.writeFileSync(mockDataPath, mockDataContent);
    console.log("Successfully injected raw accounts DB");
} else {
    console.log("raw accounts DB already injected");
}
