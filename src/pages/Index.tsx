"use client";

import React, { useState, useRef } from "react";
import * as XLSX from "xlsx";
import JSZip from "jszip";
import { saveAs } from "file-saver";
import { 
  FileSpreadsheet, 
  Upload, 
  Download, 
  Settings, 
  User, 
  Building2, 
  RefreshCw, 
  AlertTriangle, 
  CheckCircle2, 
  Globe, 
  Search, 
  Info, 
  FileCode, 
  Sliders, 
  X,
  Plus
} from "lucide-react";
import { showSuccess, showError } from "@/utils/toast";

// Interface for global header parameters
interface GlobalHeaders {
  version: string;
  sendingCompanyIN: string;
  transmittingCountry: string;
  receivingCountry: string;
  messageType: "FATCA" | "CRS" | string;
  messageRefId: string;
  docTypeIndic: string;
  docRefId: string;
  organisationName: string;
  orgTIN: string;
  issuedByCountry: string;
  filerCategory: string;
  fiCountry: string;
  fiCity: string;
  fiPostalCode: string;
  fiStreet: string;
  reportingPeriod: string;
  timestamp: string;
  contactInfo: string;
}

// Interface for the client row record mapping
interface ClientRecord {
  id: number;
  accountNumber: string;
  accountType: string;
  taxTin: string;
  firstName: string;
  middleName: string;
  lastName: string;
  customerCountryCode: string;
  residenceCountryCode: string;
  city: string;
  postalCode: string;
  streetName: string;
  tinIssuedByOrNationality: string;
  birthDate: string;
  accountBalance: number;
  currencyCode: string;
  isAccountClosed: boolean;
  selfCertificationReceived: boolean;
  dividendsAmount: number;
  interestAmount: number;
  otherAmount: number;
  customerType: "I" | "O" | string; // Individual vs Organisation
  accountHolderType: string;
  // Controlling person fallback
  controllingPersonResCountry: string;
  controllingPersonTin: string;
  controllingPersonFirstName: string;
  controllingPersonLastName: string;
  controllingPersonCountryCode: string;
  controllingPersonCity: string;
  controllingPersonStreet: string;
  controllingPersonPostalCode: string;
  // Live validation properties
  validationErrors: string[];
}

export default function Index() {
  const [selectedMode, setSelectedMode] = useState<"FATCA" | "CRS">("FATCA");
  const [fileName, setFileName] = useState<string | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  
  // Disclaimer state
  const [showDisclaimerPopup, setShowDisclaimerPopup] = useState(() => {
    return localStorage.getItem("regu_disclaimer_accepted") !== "true";
  });

  // Parsed Data state
  const [headers, setHeaders] = useState<GlobalHeaders>({
    version: "2.0.1",
    sendingCompanyIN: "GIIN12345.67890.FI.123",
    transmittingCountry: "US",
    receivingCountry: "GB",
    messageType: "FATCA",
    messageRefId: "MSG-REF-FATCA-2025-001",
    docTypeIndic: "FATCA11",
    docRefId: "DOC-REF-001",
    organisationName: "Global Wealth Management Inc",
    orgTIN: "99-9999999",
    issuedByCountry: "US",
    filerCategory: "FATCA602",
    fiCountry: "US",
    fiCity: "New York",
    fiPostalCode: "10005",
    fiStreet: "100 Wall Street",
    reportingPeriod: "2025-12-31",
    timestamp: new Date().toISOString().substring(0, 19) + "Z",
    contactInfo: "compliance@globalwealth.com",
  });

  const [records, setRecords] = useState<ClientRecord[]>([]);
  const [searchTerm, setSearchTerm] = useState("");
  const [currentPage, setCurrentPage] = useState(1);
  const [viewingRecordXml, setViewingRecordXml] = useState<{ index: number; xml: string } | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  
  const recordsPerPage = 10;

  // Escaping XML characters helper
  const escapeXml = (unsafe: any): string => {
    if (unsafe === undefined || unsafe === null) return "";
    const str = String(unsafe).trim();
    return str
      .replace(/&/g, "&")
      .replace(/</g, "<")
      .replace(/>/g, ">")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  };

  // Safe sheet value helper
  const getCellValue = (sheet: XLSX.WorkSheet, cellAddress: string): string => {
    return sheet[cellAddress] ? String(sheet[cellAddress].v).trim() : "";
  };

  // Convert boolean-like values cleanly
  const parseBool = (val: any): boolean => {
    if (!val) return false;
    const str = String(val).toLowerCase().trim();
    return str === "true" || str === "1" || str === "y" || str === "yes" || str === "closed" || str === "active";
  };

  // Trigger file selection
  const triggerFileSelect = () => {
    fileInputRef.current?.click();
  };

  // Generate individual record XML code
  const generateXmlForRecord = (row: ClientRecord, meta: GlobalHeaders, mode: "FATCA" | "CRS"): string => {
    if (mode === "FATCA") {
      return `<?xml version="1.0" encoding="UTF-8"?>
<ftc:FATCA_OECD version="${escapeXml(meta.version || '2.0.1')}" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:ftc="urn:oecd:ties:fatca:v2" xmlns:sfa="urn:oecd:ties:stffatcatypes:v2">
  <ftc:MessageSpec>
    <ftc:SendingCompanyIN>${escapeXml(meta.sendingCompanyIN)}</ftc:SendingCompanyIN>
    <ftc:TransmittingCountry>${escapeXml(meta.transmittingCountry)}</ftc:TransmittingCountry>
    <ftc:ReceivingCountry>${escapeXml(meta.receivingCountry)}</ftc:ReceivingCountry>
    <ftc:MessageType>${escapeXml(meta.messageType || 'FATCA')}</ftc:MessageType>
    <ftc:Warning>N/A</ftc:Warning>
    <ftc:Contact>${escapeXml(meta.contactInfo)}</ftc:Contact>
    <ftc:MessageRefId>${escapeXml(meta.messageRefId)}_${row.id}</ftc:MessageRefId>
    <ftc:ReportingPeriod>${escapeXml(meta.reportingPeriod)}</ftc:ReportingPeriod>
    <ftc:Timestamp>${escapeXml(meta.timestamp)}</ftc:Timestamp>
  </ftc:MessageSpec>
  <ftc:FATCA>
    <ftc:ReportingFI>
      <sfa:ResCountryCode>${escapeXml(meta.fiCountry)}</sfa:ResCountryCode>
      <sfa:TIN>${escapeXml(meta.orgTIN)}</sfa:TIN>
      <sfa:Name>${escapeXml(meta.organisationName)}</sfa:Name>
      <sfa:Address>
        <sfa:CountryCode>${escapeXml(meta.fiCountry)}</sfa:CountryCode>
        <sfa:AddressFree>${escapeXml(meta.fiStreet)}, ${escapeXml(meta.fiCity)}, ${escapeXml(meta.fiPostalCode)}</sfa:AddressFree>
      </sfa:Address>
      <ftc:FilerCategory>${escapeXml(meta.filerCategory || 'FATCA602')}</ftc:FilerCategory>
    </ftc:ReportingFI>
    <ftc:AccountReport>
      <ftc:DocSpec>
        <ftc:DocTypeIndic>${escapeXml(meta.docTypeIndic || 'FATCA11')}</ftc:DocTypeIndic>
        <ftc:DocRefId>${escapeXml(meta.docRefId)}_${escapeXml(row.accountNumber)}</ftc:DocRefId>
      </ftc:DocSpec>
      <ftc:AccountNumber>${escapeXml(row.accountNumber)}</ftc:AccountNumber>
      <ftc:AccountHolder>
        ${row.customerType === "I" ? `
        <ftc:Individual>
          <sfa:TIN>${escapeXml(row.taxTin)}</sfa:TIN>
          <sfa:Name>
            <sfa:FirstName>${escapeXml(row.firstName)}</sfa:FirstName>
            ${row.middleName ? `<sfa:MiddleName>${escapeXml(row.middleName)}</sfa:MiddleName>` : ""}
            <sfa:LastName>${escapeXml(row.lastName)}</sfa:LastName>
          </sfa:Name>
          <sfa:Address>
            <sfa:CountryCode>${escapeXml(row.customerCountryCode || row.residenceCountryCode)}</sfa:CountryCode>
            <sfa:AddressFree>${escapeXml(row.streetName)}, ${escapeXml(row.city)}, ${escapeXml(row.postalCode)}</sfa:AddressFree>
          </sfa:Address>
          <sfa:Nationality>${escapeXml(row.tinIssuedByOrNationality || meta.transmittingCountry)}</sfa:Nationality>
          <sfa:BirthInfo>
            <sfa:BirthDate>${escapeXml(row.birthDate)}</sfa:BirthDate>
          </sfa:BirthInfo>
        </ftc:Individual>
        ` : `
        <ftc:Organisation>
          <sfa:TIN>${escapeXml(row.taxTin)}</sfa:TIN>
          <sfa:Name>${escapeXml(row.lastName)}</sfa:Name>
          <sfa:Address>
            <sfa:CountryCode>${escapeXml(row.customerCountryCode || row.residenceCountryCode)}</sfa:CountryCode>
            <sfa:AddressFree>${escapeXml(row.streetName)}, ${escapeXml(row.city)}, ${escapeXml(row.postalCode)}</sfa:AddressFree>
          </sfa:Address>
        </ftc:Organisation>
        `}
      </ftc:AccountHolder>
      ${row.accountHolderType ? `<ftc:AccountHolderType>${escapeXml(row.accountHolderType)}</ftc:AccountHolderType>` : ""}
      <ftc:AccountBalance currCode="${escapeXml(row.currencyCode || 'USD')}">${escapeXml(row.accountBalance)}</ftc:AccountBalance>
      ${(Number(row.dividendsAmount) > 0 || Number(row.interestAmount) > 0 || Number(row.otherAmount) > 0) ? `
      <ftc:Payment>
        <ftc:Type>FATCA501</ftc:Type>
        <ftc:PaymentAmnt currCode="${escapeXml(row.currencyCode || 'USD')}">${escapeXml(row.dividendsAmount || 0)}</ftc:PaymentAmnt>
      </ftc:Payment>
      <ftc:Payment>
        <ftc:Type>FATCA502</ftc:Type>
        <ftc:PaymentAmnt currCode="${escapeXml(row.currencyCode || 'USD')}">${escapeXml(row.interestAmount || 0)}</ftc:PaymentAmnt>
      </ftc:Payment>
      <ftc:Payment>
        <ftc:Type>FATCA504</ftc:Type>
        <ftc:PaymentAmnt currCode="${escapeXml(row.currencyCode || 'USD')}">${escapeXml(row.otherAmount || 0)}</ftc:PaymentAmnt>
      </ftc:Payment>
      ` : ""}
      ${row.controllingPersonResCountry ? `
      <ftc:SubstantialOwner>
        <sfa:Individual>
          <sfa:TIN>${escapeXml(row.controllingPersonTin)}</sfa:TIN>
          <sfa:Name>
            <sfa:FirstName>${escapeXml(row.controllingPersonFirstName)}</sfa:FirstName>
            <sfa:LastName>${escapeXml(row.controllingPersonLastName)}</sfa:LastName>
          </sfa:Name>
          <sfa:Address>
            <sfa:CountryCode>${escapeXml(row.controllingPersonCountryCode)}</sfa:CountryCode>
            <sfa:AddressFree>${escapeXml(row.controllingPersonStreet)}, ${escapeXml(row.controllingPersonCity)}, ${escapeXml(row.controllingPersonPostalCode)}</sfa:AddressFree>
          </sfa:Address>
        </sfa:Individual>
      </ftc:SubstantialOwner>
      ` : ""}
    </ftc:AccountReport>
  </ftc:FATCA>
</ftc:FATCA_OECD>`;
    } else {
      // CRS format
      return `<?xml version="1.0" encoding="UTF-8"?>
<crs:CRS_OECD version="${escapeXml(meta.version || '3.0')}" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:crs="urn:oecd:ties:crs:v3" xmlns:stf="urn:oecd:ties:crsstf:v5" xmlns:cfc="urn:oecd:ties:commontypesfatcacrs:v2">
  <crs:MessageSpec>
    <crs:TransmittingCountry>${escapeXml(meta.transmittingCountry)}</crs:TransmittingCountry>
    <crs:ReceivingCountry>${escapeXml(meta.receivingCountry)}</crs:ReceivingCountry>
    <crs:MessageType>${escapeXml(meta.messageType || 'CRS')}</crs:MessageType>
    <crs:Warning>N/A</crs:Warning>
    <crs:Contact>${escapeXml(meta.contactInfo)}</crs:Contact>
    <crs:MessageRefId>${escapeXml(meta.messageRefId)}_${row.id}</crs:MessageRefId>
    <crs:ReportingPeriod>${escapeXml(meta.reportingPeriod)}</crs:ReportingPeriod>
    <crs:Timestamp>${escapeXml(meta.timestamp)}</crs:Timestamp>
  </crs:MessageSpec>
  <crs:CrsBody>
    <crs:ReportingFI>
      <crs:ResCountryCode>${escapeXml(meta.fiCountry)}</crs:ResCountryCode>
      <crs:TIN>${escapeXml(meta.orgTIN)}</crs:TIN>
      <crs:Name>${escapeXml(meta.organisationName)}</crs:Name>
      <crs:Address>
        <crs:CountryCode>${escapeXml(meta.fiCountry)}</crs:CountryCode>
        <crs:AddressFree>${escapeXml(meta.fiStreet)}, ${escapeXml(meta.fiCity)}, ${escapeXml(meta.fiPostalCode)}</crs:AddressFree>
      </crs:Address>
    </crs:ReportingFI>
    <crs:ReportingGroup>
      <crs:AccountReport>
        <crs:DocSpec>
          <crs:DocTypeIndic>${escapeXml(meta.docTypeIndic || 'CRS1')}</crs:DocTypeIndic>
          <crs:DocRefId>${escapeXml(meta.docRefId)}_${escapeXml(row.accountNumber)}</crs:DocRefId>
        </crs:DocSpec>
        <crs:AccountNumber>${escapeXml(row.accountNumber)}</crs:AccountNumber>
        <crs:AccountHolder>
          ${row.customerType === "I" ? `
          <crs:Individual>
            <crs:TIN>${escapeXml(row.taxTin)}</crs:TIN>
            <crs:Name>
              <crs:FirstName>${escapeXml(row.firstName)}</crs:FirstName>
              ${row.middleName ? `<crs:MiddleName>${escapeXml(row.middleName)}</crs:MiddleName>` : ""}
              <crs:LastName>${escapeXml(row.lastName)}</crs:LastName>
            </crs:Name>
            <crs:Address>
              <crs:CountryCode>${escapeXml(row.customerCountryCode || row.residenceCountryCode)}</crs:CountryCode>
              <crs:AddressFree>${escapeXml(row.streetName)}, ${escapeXml(row.city)}, ${escapeXml(row.postalCode)}</crs:AddressFree>
            </crs:Address>
            <crs:Nationality>${escapeXml(row.tinIssuedByOrNationality || meta.transmittingCountry)}</crs:Nationality>
            <crs:BirthInfo>
              <crs:BirthDate>${escapeXml(row.birthDate)}</crs:BirthDate>
            </crs:BirthInfo>
          </crs:Individual>
          ` : `
          <crs:Organisation>
            <crs:TIN>${escapeXml(row.taxTin)}</crs:TIN>
            <crs:Name>${escapeXml(row.lastName)}</crs:Name>
            <crs:Address>
              <crs:CountryCode>${escapeXml(row.customerCountryCode || row.residenceCountryCode)}</crs:CountryCode>
              <crs:AddressFree>${escapeXml(row.streetName)}, ${escapeXml(row.city)}, ${escapeXml(row.postalCode)}</crs:AddressFree>
            </crs:Address>
          </crs:Organisation>
          `}
          <crs:SelfCertificationReceived>${row.selfCertificationReceived ? "true" : "false"}</crs:SelfCertificationReceived>
        </crs:AccountHolder>
        ${row.accountHolderType ? `<crs:AccountHolderType>${escapeXml(row.accountHolderType)}</crs:AccountHolderType>` : ""}
        <crs:AccountBalance currCode="${escapeXml(row.currencyCode || 'USD')}">${escapeXml(row.accountBalance)}</crs:AccountBalance>
        ${(Number(row.dividendsAmount) > 0 || Number(row.interestAmount) > 0 || Number(row.otherAmount) > 0) ? `
        ${Number(row.dividendsAmount) > 0 ? `
        <crs:Payment>
          <crs:Type>CRS501</crs:Type>
          <crs:PaymentAmnt currCode="${escapeXml(row.currencyCode || 'USD')}">${escapeXml(row.dividendsAmount)}</crs:PaymentAmnt>
        </crs:Payment>` : ""}
        ${Number(row.interestAmount) > 0 ? `
        <crs:Payment>
          <crs:Type>CRS502</crs:Type>
          <crs:PaymentAmnt currCode="${escapeXml(row.currencyCode || 'USD')}">${escapeXml(row.interestAmount)}</crs:PaymentAmnt>
        </crs:Payment>` : ""}
        ${Number(row.otherAmount) > 0 ? `
        <crs:Payment>
          <crs:Type>CRS504</crs:Type>
          <crs:PaymentAmnt currCode="${escapeXml(row.currencyCode || 'USD')}">${escapeXml(row.otherAmount)}</crs:PaymentAmnt>
        </crs:Payment>` : ""}
        ` : ""}
        ${row.controllingPersonResCountry ? `
        <crs:ControllingPerson>
          <crs:Individual>
            <crs:TIN>${escapeXml(row.controllingPersonTin)}</crs:TIN>
            <crs:Name>
              <crs:FirstName>${escapeXml(row.controllingPersonFirstName)}</crs:FirstName>
              <crs:LastName>${escapeXml(row.controllingPersonLastName)}</sfa:LastName>
            </crs:Name>
            <crs:Address>
              <crs:CountryCode>${escapeXml(row.controllingPersonCountryCode)}</crs:CountryCode>
              <crs:AddressFree>${escapeXml(row.controllingPersonStreet)}, ${escapeXml(row.controllingPersonCity)}, ${escapeXml(row.controllingPersonPostalCode)}</crs:AddressFree>
            </crs:Address>
          </crs:Individual>
          <crs:CtrlgPersType>${escapeXml(row.accountHolderType || 'CRS811')}</crs:CtrlgPersType>
          <crs:SelfCertificationReceived>${row.selfCertificationReceived ? 'true' : 'false'}</crs:SelfCertificationReceived>
        </crs:ControllingPerson>
        ` : ""}
      </crs:AccountReport>
    </crs:ReportingGroup>
  </crs:CrsBody>
</crs:CRS_OECD>`;
    }
  };

  // Live validation logic for client records
  const validateRecord = (row: ClientRecord, mode: "FATCA" | "CRS"): string[] => {
    const errors: string[] = [];
    if (!row.accountNumber) errors.push("Missing Account Number");
    if (!row.taxTin) errors.push("Missing TIN or Tax Identifier");
    if (row.customerType === "I") {
      if (!row.firstName) errors.push("Individual lacks first name");
      if (!row.lastName) errors.push("Individual lacks last name");
      if (!row.birthDate) errors.push("Individual lacks birth date");
    } else {
      if (!row.lastName) errors.push("Organisation name missing");
    }
    if (!row.currencyCode) errors.push("Currency code missing");
    if (mode === "CRS" && !row.selfCertificationReceived && row.customerType === "I") {
      errors.push("Missing Self Certification flag under CRS Schema v3");
    }
    return errors;
  };

  // Read Excel File
  const handleExcelUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (!files || files.length === 0) return;
    parseExcel(files[0]);
  };

  const parseExcel = (file: File) => {
    setFileName(file.name);
    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const data = new Uint8Array(event.target?.result as ArrayBuffer);
        const workbook = XLSX.read(data, { type: "array" });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];

        if (!worksheet) {
          showError("The uploaded Excel workbook contains no sheets.");
          return;
        }

        // Global Parameters from Cell Map
        const parsedHeaders: GlobalHeaders = {
          version: getCellValue(worksheet, "B2") || (selectedMode === "FATCA" ? "2.0.1" : "3.0"),
          sendingCompanyIN: getCellValue(worksheet, "B3") || "GIIN-NOT-DEFINED",
          transmittingCountry: getCellValue(worksheet, "B4") || "US",
          receivingCountry: getCellValue(worksheet, "B5") || "GB",
          messageType: getCellValue(worksheet, "D2") || selectedMode,
          messageRefId: getCellValue(worksheet, "D3") || `MSG-REF-${Date.now()}`,
          docTypeIndic: getCellValue(worksheet, "D4") || (selectedMode === "FATCA" ? "FATCA11" : "CRS1"),
          docRefId: getCellValue(worksheet, "D5") || `DOC-REF-${Date.now()}`,
          organisationName: getCellValue(worksheet, "F2") || "Global Wealth FI",
          orgTIN: getCellValue(worksheet, "F3") || "TIN-999-XXXX",
          issuedByCountry: getCellValue(worksheet, "F4") || "US",
          filerCategory: getCellValue(worksheet, "F5") || "FATCA602",
          fiCountry: getCellValue(worksheet, "H2") || "US",
          fiCity: getCellValue(worksheet, "H3") || "New York",
          fiPostalCode: getCellValue(worksheet, "H4") || "10001",
          fiStreet: getCellValue(worksheet, "H5") || "Broadway Avenue",
          reportingPeriod: getCellValue(worksheet, "I2") || "2025-12-31",
          timestamp: getCellValue(worksheet, "I3") || new Date().toISOString(),
          contactInfo: getCellValue(worksheet, "I4") || "compliance@fi.org",
        };

        // Determine mode based on Excel file if specified
        if (parsedHeaders.messageType === "FATCA") {
          setSelectedMode("FATCA");
        } else if (parsedHeaders.messageType === "CRS") {
          setSelectedMode("CRS");
        }

        setHeaders(parsedHeaders);

        // Client records start from Row 8 downwards
        // Convert sheet to json array of arrays to preserve column order
        const rawRows = XLSX.utils.sheet_to_json<any[]>(worksheet, { header: 1 });
        const clientRecords: ClientRecord[] = [];

        // Row 8 in 1-based index is array index 7
        for (let i = 7; i < rawRows.length; i++) {
          const r = rawRows[i];
          if (!r || r.length === 0 || !r[0]) continue; // Skip empty rows

          const record: ClientRecord = {
            id: i - 6,
            accountNumber: String(r[0] || "").trim(),
            accountType: String(r[1] || "").trim(),
            taxTin: String(r[2] || "").trim(),
            firstName: String(r[3] || "").trim(),
            middleName: String(r[4] || "").trim(),
            lastName: String(r[5] || "").trim(),
            customerCountryCode: String(r[6] || "").trim(),
            residenceCountryCode: String(r[7] || "").trim(),
            city: String(r[8] || "").trim(),
            postalCode: String(r[9] || "").trim(),
            streetName: String(r[10] || "").trim(),
            tinIssuedByOrNationality: String(r[11] || "").trim(),
            birthDate: String(r[12] || "").trim(),
            accountBalance: Number(r[13] || 0),
            currencyCode: String(r[14] || "USD").trim(),
            isAccountClosed: parseBool(r[15]),
            selfCertificationReceived: parseBool(r[16]),
            dividendsAmount: Number(r[17] || 0),
            interestAmount: Number(r[18] || 0),
            otherAmount: Number(r[19] || 0),
            customerType: String(r[20] || "I").trim().toUpperCase() === "O" ? "O" : "I",
            accountHolderType: String(r[21] || "").trim(),
            
            // Controlling person information mapping
            controllingPersonResCountry: String(r[23] || "").trim(),
            controllingPersonTin: String(r[24] || "").trim(),
            controllingPersonFirstName: String(r[25] || "").trim(),
            controllingPersonLastName: String(r[26] || "").trim(),
            controllingPersonCountryCode: String(r[27] || "").trim(),
            controllingPersonCity: String(r[28] || "").trim(),
            controllingPersonStreet: String(r[29] || "").trim(),
            controllingPersonPostalCode: String(r[30] || "").trim(),

            validationErrors: [],
          };

          // Attach error validations
          record.validationErrors = validateRecord(record, selectedMode);
          clientRecords.push(record);
        }

        setRecords(clientRecords);
        setCurrentPage(1);
        showSuccess(`Successfully loaded ${clientRecords.length} regulatory records!`);
      } catch (err) {
        showError("Failed to parse the file. Please ensure it aligns with the legacy structure.");
        console.error(err);
      }
    };
    reader.readAsArrayBuffer(file);
  };

  // Drag and drop events
  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(true);
  };

  const handleDragLeave = () => {
    setIsDragging(false);
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    const files = e.dataTransfer.files;
    if (files && files.length > 0) {
      parseExcel(files[0]);
    }
  };

  // Generate Sample Excel File for Officer convenience!
  const downloadSampleExcel = () => {
    try {
      const wb = XLSX.utils.book_new();
      
      // Initialize layout with empty cells
      const dataMatrix: any[][] = Array.from({ length: 15 }, () => Array(32).fill(""));

      // Set global parameter markers
      dataMatrix[0][0] = "METADATA BLOCK"; 
      dataMatrix[1][0] = "Version";       dataMatrix[1][1] = selectedMode === "FATCA" ? "2.0.1" : "3.0";
      dataMatrix[2][0] = "SendingCompanyIN"; dataMatrix[2][1] = "GIIN99999.FI.840";
      dataMatrix[3][0] = "TransmittingCountry"; dataMatrix[3][1] = "US";
      dataMatrix[4][0] = "ReceivingCountry"; dataMatrix[4][1] = "GB";

      dataMatrix[1][2] = "MessageType";   dataMatrix[1][3] = selectedMode;
      dataMatrix[2][2] = "MessageRefId";  dataMatrix[2][3] = `MSG-REF-${selectedMode}-2025`;
      dataMatrix[3][2] = "DocTypeIndic";  dataMatrix[3][3] = selectedMode === "FATCA" ? "FATCA11" : "CRS1";
      dataMatrix[4][2] = "DocRefId";      dataMatrix[4][3] = `DOC-REF-${selectedMode}-001`;

      dataMatrix[1][4] = "Org Name";      dataMatrix[1][5] = "Heritage Mutual Trust";
      dataMatrix[2][4] = "Org TIN";       dataMatrix[2][5] = "88-1234567";
      dataMatrix[3][4] = "IssuedBy";      dataMatrix[3][5] = "US";
      dataMatrix[4][4] = "FilerCategory";  dataMatrix[4][5] = "FATCA602";

      dataMatrix[1][7] = "US"; // H2 FICountry
      dataMatrix[2][7] = "Boston"; // H3 FICity
      dataMatrix[3][7] = "02108"; // H4 FIPostalCode
      dataMatrix[4][7] = "50 State Street"; // H5 FIStreet

      dataMatrix[1][8] = "2025-12-31"; // I2 ReportingPeriod
      dataMatrix[2][8] = new Date().toISOString(); // I3 Timestamp
      dataMatrix[3][8] = "compliance@heritagetrust.com"; // I4 ContactInfo

      // Row 7 (Index 6) has column headers for client data array
      dataMatrix[6] = [
        "Account Number", "Account Type", "Tax TIN", "First Name", "Middle Name", "Last/Org Name",
        "Cust Country", "Res Country", "City", "Postal Code", "Street Name", "TIN IssuedBy/Nationality",
        "Birth Date", "Account Balance", "Currency", "Is Closed", "Self Cert Received",
        "Dividends Amount", "Interest Amount", "Other Amount", "Cust Type (I/O)", "AccountHolder Type",
        "", "CP Res Country", "CP TIN", "CP First Name", "CP Last Name", "CP Country", "CP City", "CP Street", "CP Postal"
      ];

      // Row 8 onwards (Index 7+) contains sample rows
      dataMatrix[7] = [
        "ACCT-990231", "Checking", "TIN-US-88432", "Sarah", "Jane", "Connor",
        "US", "US", "Los Angeles", "90001", "120 Main St", "US",
        "1985-06-15", 450000.00, "USD", "FALSE", "TRUE",
        1500, 450, 0, "I", "FATCA101",
        "", "", "", "", "", "", "", "", ""
      ];

      dataMatrix[8] = [
        "ACCT-112009", "Brokerage", "TIN-GB-11223", "James", "", "Bond",
        "GB", "GB", "London", "SW1A 1AA", "10 Downing St", "GB",
        "1972-11-25", 8954000.50, "GBP", "FALSE", "TRUE",
        12000, 8500, 450, "I", "CRS101",
        "", "GB", "CP-TIN-3232", "Moneypenny", "Eve", "GB", "London", "7 Vauxhall", "SE1 7NX"
      ];

      dataMatrix[9] = [
        "CORP-84729", "Corporate Savings", "TIN-ORG-543", "", "", "Cyberdyne Systems LLC",
        "US", "US", "Sunnyvale", "94089", "455 Clyde Ave", "US",
        "2002-10-10", 12500000.00, "USD", "FALSE", "TRUE",
        0, 14500, 1800, "O", "FATCA102",
        "", "", "", "", "", "", "", "", ""
      ];

      const ws = XLSX.utils.aoa_to_sheet(dataMatrix);
      XLSX.utils.book_append_sheet(wb, ws, "Regulatory Data");
      
      const wbout = XLSX.write(wb, { bookType: "xlsx", type: "array" });
      const blob = new Blob([wbout], { type: "application/octet-stream" });
      saveAs(blob, `Compliance_Ledger_${selectedMode}_Template.xlsx`);
      showSuccess(`Downloaded custom sample ${selectedMode} template spreadsheet!`);
    } catch (e) {
      showError("Could not generate sample excel sheet.");
    }
  };

  // Build the complete bundle of separate XMLs in a ZIP archive
  const processAndDownloadArchive = async () => {
    if (records.length === 0) {
      showError("No regulatory data loaded. Please upload or generate a template first.");
      return;
    }

    const zip = new JSZip();
    const folder = zip.folder(`Split_${selectedMode}_Filing_Archive`);

    records.forEach((row) => {
      const xmlString = generateXmlForRecord(row, headers, selectedMode);
      // Create readable distinct name for each client record row
      const safeName = row.lastName ? row.lastName.replace(/[^a-zA-Z0-9]/g, "_") : `Record_${row.id}`;
      const filename = `Report_Acc_${row.accountNumber || row.id}_${safeName}.xml`;
      folder?.file(filename, xmlString);
    });

    try {
      const content = await zip.generateAsync({ type: "blob" });
      saveAs(content, `XML_Archive_${selectedMode}_${headers.reportingPeriod || "2025"}.zip`);
      showSuccess(`Successfully zipped and downloaded ${records.length} XML files!`);
    } catch (err) {
      showError("Compression of XML documents failed.");
    }
  };

  // Search filtered records
  const filteredRecords = records.filter((row) => {
    const searchString = `${row.accountNumber} ${row.firstName} ${row.lastName} ${row.taxTin} ${row.customerCountryCode}`.toLowerCase();
    return searchString.includes(searchTerm.toLowerCase());
  });

  // Paginated View
  const paginatedRecords = filteredRecords.slice(
    (currentPage - 1) * recordsPerPage,
    currentPage * recordsPerPage
  );

  const totalPages = Math.ceil(filteredRecords.length / recordsPerPage);

  const hasValidationErrors = records.some((r) => r.validationErrors.length > 0);

  return (
    <div className="min-h-screen bg-slate-900 text-slate-100 flex flex-col antialiased">
      {/* Disclaimer Top Banner Alert */}
      <div className="bg-amber-500/10 border-b border-amber-500/20 text-amber-200 px-6 py-3.5 text-xs flex items-start gap-3">
        <AlertTriangle className="h-4.5 w-4.5 text-amber-500 shrink-0 mt-0.5" />
        <p className="leading-relaxed">
          <span className="font-bold text-amber-400">Disclaimer:</span> This application operates strictly as a stateless, client-side data transformer. All Excel parsing and XML generation occur entirely within local browser memory; no data is ever transmitted, stored, or logged externally. The tool is provided "as-is" without warranties of any kind. Final verification of XML schema compliance, data accuracy, and successful submission remains the sole responsibility of the filing entity.
        </p>
      </div>

      {/* Header Banner */}
      <header className="border-b border-slate-800 bg-slate-950/80 backdrop-blur px-6 py-4 flex flex-col md:flex-row md:items-center justify-between gap-4">
        <div className="flex items-center gap-3">
          <div className="bg-emerald-600 p-2.5 rounded-lg text-white shadow-lg shadow-emerald-900/30">
            <FileSpreadsheet className="h-6 w-6" />
          </div>
          <div>
            <h1 className="font-bold text-xl tracking-tight text-white flex items-center gap-2">
              ReguSplit <span className="text-xs bg-emerald-500/10 text-emerald-400 border border-emerald-500/20 px-2 py-0.5 rounded-full font-mono">v1.2</span>
            </h1>
            <p className="text-xs text-slate-400">Regulatory XML Splitting & Compliance Validation Ledger Platform</p>
          </div>
        </div>

        {/* Switch Selector */}
        <div className="flex items-center gap-2 bg-slate-900 p-1 rounded-xl border border-slate-800">
          <button
            onClick={() => {
              setSelectedMode("FATCA");
              // Also update headers if needed
              setHeaders(prev => ({
                ...prev,
                version: "2.0.1",
                messageType: "FATCA",
                docTypeIndic: "FATCA11"
              }));
              showSuccess("Switched template configuration rules to FATCA (2.0.1)");
            }}
            className={`px-4 py-2 rounded-lg text-xs font-semibold transition-all ${
              selectedMode === "FATCA"
                ? "bg-emerald-600 text-white shadow-md shadow-emerald-900/20"
                : "text-slate-400 hover:text-white"
            }`}
          >
            FATCA (v2.0.1)
          </button>
          <button
            onClick={() => {
              setSelectedMode("CRS");
              setHeaders(prev => ({
                ...prev,
                version: "3.0",
                messageType: "CRS",
                docTypeIndic: "CRS1"
              }));
              showSuccess("Switched template configuration rules to CRS (v3.0)");
            }}
            className={`px-4 py-2 rounded-lg text-xs font-semibold transition-all ${
              selectedMode === "CRS"
                ? "bg-emerald-600 text-white shadow-md shadow-emerald-900/20"
                : "text-slate-400 hover:text-white"
            }`}
          >
            CRS (v3.0)
          </button>
        </div>
      </header>

      {/* Main Container */}
      <main className="flex-1 p-6 max-w-7xl mx-auto w-full grid grid-cols-1 lg:grid-cols-12 gap-6">
        
        {/* Left Column: Upload and Global Setup */}
        <div className="lg:col-span-4 flex flex-col gap-6">
          
          {/* Upload Area */}
          <div className="bg-slate-950 border border-slate-800 rounded-xl p-5 shadow-xl">
            <h2 className="text-sm font-bold text-slate-300 uppercase tracking-wider mb-3 flex items-center gap-2">
              <Upload className="h-4 w-4 text-emerald-500" />
              Source Excel Upload
            </h2>

            <div
              onDragOver={handleDragOver}
              onDragLeave={handleDragLeave}
              onDrop={handleDrop}
              onClick={triggerFileSelect}
              className={`border-2 border-dashed rounded-xl p-6 text-center cursor-pointer transition-all duration-200 ${
                isDragging
                  ? "border-emerald-500 bg-emerald-500/10 text-emerald-300"
                  : fileName
                  ? "border-slate-700 bg-slate-900/40 hover:border-slate-600 text-slate-300"
                  : "border-slate-800 bg-slate-900/20 hover:border-slate-700 text-slate-400"
              }`}
            >
              <input
                type="file"
                ref={fileInputRef}
                onChange={handleExcelUpload}
                accept=".xlsx, .xls"
                className="hidden"
              />
              <FileSpreadsheet className={`mx-auto h-12 w-12 mb-3 ${fileName ? "text-emerald-400 animate-pulse" : "text-slate-500"}`} />
              
              {fileName ? (
                <div>
                  <p className="text-sm font-semibold text-slate-200 truncate">{fileName}</p>
                  <p className="text-xs text-emerald-400 mt-1">Ready for split processing</p>
                </div>
              ) : (
                <div>
                  <p className="text-sm font-medium">Drag & drop your Excel template here</p>
                  <p className="text-xs text-slate-500 mt-1">Supports legacy layout matrices</p>
                </div>
              )}
            </div>

            <div className="mt-4 flex flex-col gap-2">
              <button
                onClick={downloadSampleExcel}
                className="w-full py-2 px-3 bg-slate-900 hover:bg-slate-850 text-xs text-slate-200 font-semibold rounded-lg border border-slate-850 hover:border-slate-750 transition flex items-center justify-center gap-2"
              >
                <Download className="h-3.5 w-3.5 text-emerald-400" />
                Download Sample {selectedMode} Sheet
              </button>
              <p className="text-[10px] text-slate-500 text-center leading-relaxed">
                Ensure spreadsheets follow correct Row 2-5 metadata parameters & start client ledger entries at Row 8.
              </p>
            </div>
          </div>

          {/* Global Parameters Modifier */}
          <div className="bg-slate-950 border border-slate-800 rounded-xl p-5 shadow-xl flex-1 flex flex-col">
            <div className="flex items-center justify-between mb-3">
              <h2 className="text-sm font-bold text-slate-300 uppercase tracking-wider flex items-center gap-2">
                <Sliders className="h-4 w-4 text-emerald-500" />
                Global Schema Headers
              </h2>
              <span className="text-xs text-slate-500 font-mono">Row 2 - 5 Parameters</span>
            </div>

            <div className="grid grid-cols-2 gap-3 text-xs overflow-y-auto max-h-[360px] pr-1 scrollbar-thin scrollbar-thumb-slate-800">
              <div>
                <label className="text-slate-400 block mb-1">Schema Version (B2)</label>
                <input
                  type="text"
                  value={headers.version}
                  onChange={(e) => setHeaders({ ...headers, version: e.target.value })}
                  className="w-full bg-slate-900 border border-slate-800 rounded px-2.5 py-1.5 focus:border-emerald-500 text-slate-200"
                />
              </div>
              <div>
                <label className="text-slate-400 block mb-1">Sending FI IN (B3)</label>
                <input
                  type="text"
                  value={headers.sendingCompanyIN}
                  onChange={(e) => setHeaders({ ...headers, sendingCompanyIN: e.target.value })}
                  className="w-full bg-slate-900 border border-slate-800 rounded px-2.5 py-1.5 focus:border-emerald-500 text-slate-200"
                />
              </div>
              <div>
                <label className="text-slate-400 block mb-1">Transmit Country (B4)</label>
                <input
                  type="text"
                  value={headers.transmittingCountry}
                  onChange={(e) => setHeaders({ ...headers, transmittingCountry: e.target.value })}
                  className="w-full bg-slate-900 border border-slate-800 rounded px-2.5 py-1.5 focus:border-emerald-500 text-slate-200 text-center uppercase"
                />
              </div>
              <div>
                <label className="text-slate-400 block mb-1">Receive Country (B5)</label>
                <input
                  type="text"
                  value={headers.receivingCountry}
                  onChange={(e) => setHeaders({ ...headers, receivingCountry: e.target.value })}
                  className="w-full bg-slate-900 border border-slate-800 rounded px-2.5 py-1.5 focus:border-emerald-500 text-slate-200 text-center uppercase"
                />
              </div>
              <div>
                <label className="text-slate-400 block mb-1">Message ID (D3)</label>
                <input
                  type="text"
                  value={headers.messageRefId}
                  onChange={(e) => setHeaders({ ...headers, messageRefId: e.target.value })}
                  className="w-full col-span-2 bg-slate-900 border border-slate-800 rounded px-2.5 py-1.5 focus:border-emerald-500 text-slate-200"
                />
              </div>
              <div>
                <label className="text-slate-400 block mb-1">Doc Type Indic (D4)</label>
                <input
                  type="text"
                  value={headers.docTypeIndic}
                  onChange={(e) => setHeaders({ ...headers, docTypeIndic: e.target.value })}
                  className="w-full bg-slate-900 border border-slate-800 rounded px-2.5 py-1.5 focus:border-emerald-500 text-slate-200"
                />
              </div>
              <div>
                <label className="text-slate-400 block mb-1">Filer Org (F2)</label>
                <input
                  type="text"
                  value={headers.organisationName}
                  onChange={(e) => setHeaders({ ...headers, organisationName: e.target.value })}
                  className="w-full bg-slate-900 border border-slate-800 rounded px-2.5 py-1.5 focus:border-emerald-500 text-slate-200"
                />
              </div>
              <div>
                <label className="text-slate-400 block mb-1">Org TIN (F3)</label>
                <input
                  type="text"
                  value={headers.orgTIN}
                  onChange={(e) => setHeaders({ ...headers, orgTIN: e.target.value })}
                  className="w-full bg-slate-900 border border-slate-800 rounded px-2.5 py-1.5 focus:border-emerald-500 text-slate-200"
                />
              </div>
              <div>
                <label className="text-slate-400 block mb-1">Reporting Period (I2)</label>
                <input
                  type="text"
                  value={headers.reportingPeriod}
                  onChange={(e) => setHeaders({ ...headers, reportingPeriod: e.target.value })}
                  className="w-full bg-slate-900 border border-slate-800 rounded px-2.5 py-1.5 focus:border-emerald-500 text-slate-200 text-center"
                />
              </div>
              {selectedMode === "FATCA" && (
                <div className="col-span-2">
                  <label className="text-slate-400 block mb-1">Filer Category (F5)</label>
                  <input
                    type="text"
                    value={headers.filerCategory}
                    onChange={(e) => setHeaders({ ...headers, filerCategory: e.target.value })}
                    className="w-full bg-slate-900 border border-slate-800 rounded px-2.5 py-1.5 focus:border-emerald-500 text-slate-200"
                  />
                </div>
              )}
              <div className="col-span-2">
                <label className="text-slate-400 block mb-1">FI Address (Street, City, Postal)</label>
                <div className="grid grid-cols-3 gap-1">
                  <input
                    type="text"
                    placeholder="Street"
                    value={headers.fiStreet}
                    onChange={(e) => setHeaders({ ...headers, fiStreet: e.target.value })}
                    className="bg-slate-900 border border-slate-800 rounded px-2 py-1 text-slate-200 text-[11px]"
                  />
                  <input
                    type="text"
                    placeholder="City"
                    value={headers.fiCity}
                    onChange={(e) => setHeaders({ ...headers, fiCity: e.target.value })}
                    className="bg-slate-900 border border-slate-800 rounded px-2 py-1 text-slate-200 text-[11px]"
                  />
                  <input
                    type="text"
                    placeholder="Postal"
                    value={headers.fiPostalCode}
                    onChange={(e) => setHeaders({ ...headers, fiPostalCode: e.target.value })}
                    className="bg-slate-900 border border-slate-800 rounded px-2 py-1 text-slate-200 text-[11px]"
                  />
                </div>
              </div>
            </div>
            
            <div className="mt-auto pt-4 border-t border-slate-850 flex items-center justify-between text-xs text-slate-400">
              <span>Filing Schema Version matches:</span>
              <span className="font-mono text-emerald-400 bg-emerald-500/5 px-2 py-0.5 rounded border border-emerald-500/10">
                {selectedMode === "FATCA" ? "v2.0.1" : "v3.0"}
              </span>
            </div>
          </div>

        </div>

        {/* Right Column: Records Validation table & Interactive split archive trigger */}
        <div className="lg:col-span-8 flex flex-col gap-6">
          
          {/* Main Action Bar */}
          <div className="bg-slate-950 border border-slate-800 rounded-xl p-5 shadow-xl flex flex-col sm:flex-row items-center justify-between gap-4">
            <div className="text-center sm:text-left">
              <h3 className="font-bold text-slate-200 flex items-center gap-2 justify-center sm:justify-start">
                {records.length > 0 ? (
                  <>
                    <CheckCircle2 className="h-5 w-5 text-emerald-400 animate-bounce" />
                    <span>Loaded {records.length} compliance records ready for archiving</span>
                  </>
                ) : (
                  <>
                    <Info className="h-5 w-5 text-slate-400" />
                    <span>Regulatory validation environment</span>
                  </>
                )}
              </h3>
              <p className="text-xs text-slate-400 mt-1">
                {records.length > 0 
                  ? "Validation checks ran dynamically against current guidelines."
                  : "Please import a template sheet from the left sidebar to start validation."}
              </p>
            </div>

            <button
              onClick={processAndDownloadArchive}
              disabled={records.length === 0}
              className={`w-full sm:w-auto py-3 px-6 rounded-xl font-bold text-xs uppercase tracking-wider shadow-lg flex items-center justify-center gap-2.5 transition-all duration-200 ${
                records.length > 0
                  ? "bg-emerald-600 hover:bg-emerald-500 text-white shadow-emerald-900/30 hover:scale-[1.02]"
                  : "bg-slate-900 text-slate-500 border border-slate-850 cursor-not-allowed"
              }`}
            >
              <FileCode className="h-4.5 w-4.5" />
              Process & Download Split XML Archive
            </button>
          </div>

          {/* Validation Table and Preview */}
          <div className="bg-slate-950 border border-slate-800 rounded-xl shadow-xl flex-1 flex flex-col overflow-hidden min-h-[450px]">
            <div className="p-5 border-b border-slate-850 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
              <div className="flex items-center gap-2.5">
                <h3 className="font-bold text-sm text-slate-200 uppercase tracking-wider">
                  Filing Validation Ledger Grid
                </h3>
                {records.length > 0 && (
                  <span className={`text-[10px] font-bold px-2.5 py-0.5 rounded-full ${hasValidationErrors ? "bg-amber-500/10 text-amber-400 border border-amber-500/20" : "bg-emerald-500/10 text-emerald-400 border border-emerald-500/20"}`}>
                    {hasValidationErrors ? "Warnings / Errors Detected" : "100% Validated"}
                  </span>
                )}
              </div>

              {/* Search Bar */}
              <div className="relative max-w-xs w-full">
                <Search className="absolute left-3 top-2.5 h-4 w-4 text-slate-500" />
                <input
                  type="text"
                  placeholder="Search accounts, names..."
                  value={searchTerm}
                  onChange={(e) => setSearchTerm(e.target.value)}
                  className="w-full bg-slate-900 border border-slate-850 rounded-lg pl-9 pr-4 py-1.5 text-xs text-slate-200 focus:outline-none focus:border-emerald-500 placeholder:text-slate-500"
                />
              </div>
            </div>

            {/* Grid Container */}
            <div className="flex-1 overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="border-b border-slate-850 bg-slate-900/40 text-slate-400 font-semibold uppercase tracking-wider">
                    <th className="p-4">Acc No / Type</th>
                    <th className="p-4">Account Holder / Type</th>
                    <th className="p-4">Tax TIN</th>
                    <th className="p-4">Residence</th>
                    <th className="p-4 text-right">Balance & Payments</th>
                    <th className="p-4 text-center">XML Preview</th>
                    <th className="p-4 text-center">Status</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-850">
                  {records.length === 0 ? (
                    <tr>
                      <td colSpan={7} className="p-12 text-center text-slate-500">
                        <FileSpreadsheet className="h-10 w-10 mx-auto text-slate-600 mb-3" />
                        <p className="font-semibold text-slate-400">Compliance ledger is empty</p>
                        <p className="text-[11px] text-slate-500 mt-1">Please drop an excel ledger file or click sample generation to view real-time validation grids.</p>
                      </td>
                    </tr>
                  ) : filteredRecords.length === 0 ? (
                    <tr>
                      <td colSpan={7} className="p-8 text-center text-slate-500">
                        No matches found for search query "{searchTerm}"
                      </td>
                    </tr>
                  ) : (
                    paginatedRecords.map((row) => (
                      <tr key={row.id} className="hover:bg-slate-900/30 transition-colors">
                        <td className="p-4">
                          <div className="font-mono font-bold text-emerald-400">{row.accountNumber || "N/A"}</div>
                          <div className="text-[10px] text-slate-400 mt-0.5">{row.accountType || "Savings/Checking"}</div>
                        </td>
                        <td className="p-4">
                          <div className="font-semibold text-slate-200 flex items-center gap-1.5">
                            {row.customerType === "I" ? (
                              <User className="h-3 w-3 text-slate-400" />
                            ) : (
                              <Building2 className="h-3 w-3 text-slate-400" />
                            )}
                            {row.customerType === "I" 
                              ? `${row.firstName} ${row.lastName}`
                              : row.lastName}
                          </div>
                          <div className="text-[10px] text-slate-500 flex items-center gap-1 mt-0.5">
                            <span className="bg-slate-900 px-1.5 py-0.5 rounded font-semibold text-slate-400">
                              {row.customerType === "I" ? "Individual" : "Entity"}
                            </span>
                            {row.accountHolderType && (
                              <span className="text-slate-400">({row.accountHolderType})</span>
                            )}
                          </div>
                        </td>
                        <td className="p-4 font-mono text-slate-300">
                          {row.taxTin || <span className="text-amber-500 font-bold">MISSING</span>}
                        </td>
                        <td className="p-4">
                          <div className="flex items-center gap-1.5">
                            <Globe className="h-3.5 w-3.5 text-slate-500" />
                            <span className="font-bold text-slate-300 uppercase">{row.residenceCountryCode || row.customerCountryCode || "N/A"}</span>
                          </div>
                          <div className="text-[10px] text-slate-500 mt-0.5 max-w-[120px] truncate">{row.city}</div>
                        </td>
                        <td className="p-4 text-right">
                          <div className="font-bold text-slate-200 font-mono">
                            {row.accountBalance.toLocaleString(undefined, { minimumFractionDigits: 2 })} {row.currencyCode}
                          </div>
                          <div className="text-[10px] text-slate-500 mt-0.5">
                            Div: {row.dividendsAmount} | Int: {row.interestAmount}
                          </div>
                        </td>
                        <td className="p-4 text-center">
                          <button
                            onClick={() => setViewingRecordXml({
                              index: row.id,
                              xml: generateXmlForRecord(row, headers, selectedMode)
                            })}
                            className="text-emerald-400 hover:text-emerald-300 font-semibold underline text-[11px]"
                          >
                            Inspect XML
                          </button>
                        </td>
                        <td className="p-4 text-center">
                          {row.validationErrors.length > 0 ? (
                            <div className="group relative inline-block cursor-help">
                              <AlertTriangle className="h-5 w-5 text-amber-500 mx-auto" />
                              <div className="pointer-events-none absolute bottom-full left-1/2 -translate-x-1/2 mb-2 w-48 bg-slate-950 border border-slate-850 p-2.5 rounded shadow-xl text-left text-[10px] leading-relaxed hidden group-hover:block z-20">
                                <p className="font-bold text-amber-400 mb-1">Failed Schema Rules:</p>
                                <ul className="list-disc list-inside space-y-1 text-slate-300">
                                  {row.validationErrors.map((err, idx) => (
                                    <li key={idx}>{err}</li>
                                  ))}
                                </ul>
                              </div>
                            </div>
                          ) : (
                            <CheckCircle2 className="h-5 w-5 text-emerald-500 mx-auto" />
                          )}
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>

            {/* Pagination footer */}
            {records.length > 0 && (
              <div className="p-4 border-t border-slate-850 bg-slate-950/60 flex flex-col sm:flex-row items-center justify-between gap-4">
                <span className="text-[11px] text-slate-400">
                  Showing <span className="text-slate-200 font-bold">{Math.min(filteredRecords.length, (currentPage - 1) * recordsPerPage + 1)}</span> to{" "}
                  <span className="text-slate-200 font-bold">{Math.min(filteredRecords.length, currentPage * recordsPerPage)}</span> of{" "}
                  <span className="text-slate-200 font-bold">{filteredRecords.length}</span> parsed client records
                </span>

                <div className="flex items-center gap-1.5">
                  <button
                    onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
                    disabled={currentPage === 1}
                    className="px-3 py-1 bg-slate-900 border border-slate-850 text-[11px] font-medium rounded hover:bg-slate-850 disabled:opacity-50 text-slate-300"
                  >
                    Previous
                  </button>
                  <span className="text-[11px] text-slate-400 px-2">
                    Page {currentPage} of {totalPages || 1}
                  </span>
                  <button
                    onClick={() => setCurrentPage((p) => Math.min(totalPages, p + 1))}
                    disabled={currentPage === totalPages}
                    className="px-3 py-1 bg-slate-900 border border-slate-850 text-[11px] font-medium rounded hover:bg-slate-850 disabled:opacity-50 text-slate-300"
                  >
                    Next
                  </button>
                </div>
              </div>
            )}
          </div>

        </div>
      </main>

      {/* XML Inspector Modal */}
      {viewingRecordXml && (
        <div className="fixed inset-0 bg-black/60 backdrop-blur-sm flex items-center justify-center p-4 z-50 animate-fade-in">
          <div className="bg-slate-950 border border-slate-800 rounded-xl w-full max-w-3xl overflow-hidden shadow-2xl flex flex-col max-h-[85vh]">
            <div className="p-4 bg-slate-900 border-b border-slate-850 flex items-center justify-between">
              <div className="flex items-center gap-2">
                <FileCode className="h-5 w-5 text-emerald-400" />
                <span className="font-bold text-sm text-slate-200">
                  XML Structure Preview - Record ID: {viewingRecordXml.index} ({selectedMode})
                </span>
              </div>
              <button
                onClick={() => setViewingRecordXml(null)}
                className="text-slate-400 hover:text-slate-200"
              >
                <X className="h-5 w-5" />
              </button>
            </div>
            
            <div className="p-4 overflow-auto flex-1 bg-slate-900/60 font-mono text-[11px] text-emerald-300 leading-relaxed whitespace-pre select-all">
              {viewingRecordXml.xml}
            </div>

            <div className="p-4 bg-slate-900 border-t border-slate-850 flex items-center justify-between">
              <p className="text-slate-400 text-xs">
                Tip: Press CTR+A inside the preview panel to copy the raw XML schema.
              </p>
              <button
                onClick={() => {
                  navigator.clipboard.writeText(viewingRecordXml.xml);
                  showSuccess("XML schema copied to clipboard!");
                }}
                className="bg-emerald-600 hover:bg-emerald-500 text-white font-bold text-xs uppercase px-4 py-2 rounded-lg transition"
              >
                Copy Scheme
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Disclaimer Popup Dialog Modal */}
      {showDisclaimerPopup && (
        <div className="fixed inset-0 bg-black/80 backdrop-blur-sm flex items-center justify-center p-4 z-50 animate-fade-in">
          <div className="bg-slate-950 border border-slate-800 rounded-xl w-full max-w-xl overflow-hidden shadow-2xl flex flex-col p-6 gap-4">
            <div className="flex items-center gap-2.5 text-amber-400">
              <AlertTriangle className="h-6 w-6" />
              <h3 className="font-bold text-lg text-slate-100">
                Stateless Operation Notice
              </h3>
            </div>
            
            <div className="space-y-3 text-xs leading-relaxed text-slate-300 border-y border-slate-850 py-4 my-2">
              <p className="font-semibold text-slate-200">
                Please read and accept the regulatory compliance disclaimer to proceed:
              </p>
              <p>
                This application operates strictly as a stateless, client-side data transformer. All Excel parsing and XML generation occur entirely within local browser memory; no data is ever transmitted, stored, or logged externally.
              </p>
              <p>
                The tool is provided "as-is" without warranties of any kind. Final verification of XML schema compliance, data accuracy, and successful submission remains the sole responsibility of the filing entity.
              </p>
            </div>

            <div className="flex items-center justify-between mt-2 gap-4">
              <p className="text-[10px] text-slate-500 max-w-[60%]">
                By clicking accept, you acknowledge and agree to these terms.
              </p>
              <button
                onClick={() => {
                  localStorage.setItem("regu_disclaimer_accepted", "true");
                  setShowDisclaimerPopup(false);
                  showSuccess("Disclaimer accepted. Safe client-side mode active.");
                }}
                className="bg-emerald-600 hover:bg-emerald-500 text-white font-bold text-xs uppercase px-5 py-2.5 rounded-lg transition shrink-0"
              >
                I Understand & Accept
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Footer Branding */}
      <footer className="border-t border-slate-800 bg-slate-950 py-4 text-center text-xs text-slate-500">
        <p>
          © 2026 Stateless FATCA and CRS XML Transformer. Built for seamless compliance officers worldwide. Maintained by{" "}
          <a 
            href="https://www.crisrendoque.com" 
            target="_blank" 
            rel="noopener noreferrer" 
            className="text-emerald-400 hover:underline"
          >
            Cris
          </a>
        </p>
      </footer>
    </div>
  );
}