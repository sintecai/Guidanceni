import { useState, useEffect, useRef, useCallback } from "react";

// ─── SheetJS ──────────────────────────────────────────────────────────────────
let _xlsxReady = false, _xlsxQueue = [];
function withXLSX(cb) {
  if (_xlsxReady) { cb(window.XLSX); return; }
  _xlsxQueue.push(cb);
  if (document.getElementById("__sheetjs__")) return;
  const s = document.createElement("script");
  s.id = "__sheetjs__";
  s.src = "https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js";
  s.onload = () => { _xlsxReady = true; _xlsxQueue.forEach(fn => fn(window.XLSX)); _xlsxQueue = []; };
  document.head.appendChild(s);
}
function exportXLSX(records, fields, moduleId, onDone, onError) {
  withXLSX(XLSX => {
    try {
      const hdr = fields.map(f => f.label);
      const rows = records.map(r => fields.map(f => { const v = r[f.key]; return v != null && v !== "" ? String(v) : ""; }));
      const ws = XLSX.utils.aoa_to_sheet([hdr, ...rows]);
      ws["!cols"] = hdr.map((h, ci) => ({ wch: Math.min(Math.max(h.length, ...rows.map(r => (r[ci]||"").length), 10), 52) }));
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, moduleId.slice(0, 31));
      const fn = `GUIDANCEPLUSNI_${moduleId}_${new Date().toISOString().slice(0,10)}.xlsx`;
      XLSX.writeFile(wb, fn);
      onDone(fn, records.length);
    } catch(e) { onError(e); }
  });
}

// ─── In-memory file store ─────────────────────────────────────────────────────
const FILE_STORE = new Map();

// ─── Design tokens ────────────────────────────────────────────────────────────
const C = {
  bg0:"#0f1117", bg1:"#16191f", bg2:"#1e2128", bg3:"#252830",
  border:"#2a2d35", borderFaint:"#1e2128",
  text:"#e8eaed", textMuted:"#9aa0ad", textFaint:"#4a5568",
  green:"#4ade80", greenBg:"#1a2e1a", greenBorder:"#4ade8044",
  red:"#ef4444", blue:"#3b82f6", amber:"#f59e0b",
  purple:"#8b5cf6",
};

const S = {
  shell:{ display:"flex", height:"100vh", fontFamily:"'Segoe UI',system-ui,sans-serif", background:C.bg0, color:C.text, overflow:"hidden" },
  sidebar:{ width:228, background:C.bg1, borderRight:`1px solid ${C.border}`, display:"flex", flexDirection:"column", flexShrink:0, overflowY:"auto" },
  navItem:(on,col)=>({ display:"flex", alignItems:"center", gap:10, padding:"9px 14px", cursor:"pointer", borderRadius:8, margin:"2px 8px",
    background:on?col+"22":"transparent", borderLeft:on?`3px solid ${col}`:"3px solid transparent",
    color:on?"#fff":C.textMuted, fontSize:13, fontWeight:on?600:400, transition:"all .15s", userSelect:"none" }),
  main:{ flex:1, display:"flex", flexDirection:"column", overflow:"hidden" },
  topbar:{ background:C.bg1, borderBottom:`1px solid ${C.border}`, padding:"14px 22px", display:"flex", alignItems:"center", justifyContent:"space-between", flexShrink:0 },
  content:{ flex:1, overflow:"auto", padding:22 },
  card:{ background:C.bg1, border:`1px solid ${C.border}`, borderRadius:12, padding:18, marginBottom:14 },
  statsRow:{ display:"grid", gridTemplateColumns:"repeat(auto-fit,minmax(130px,1fr))", gap:10, marginBottom:18 },
  statCard:(col)=>({ background:C.bg1, border:`1px solid ${col}44`, borderRadius:10, padding:"12px 14px", borderTop:`3px solid ${col}` }),
  btnPrimary:(col)=>({ background:col, color:"#fff", border:"none", borderRadius:8, padding:"8px 15px", cursor:"pointer", fontSize:13, fontWeight:600, display:"inline-flex", alignItems:"center", gap:6, whiteSpace:"nowrap" }),
  btnSecondary:{ background:"transparent", color:C.textMuted, border:`1px solid ${C.border}`, borderRadius:8, padding:"7px 13px", cursor:"pointer", fontSize:13, display:"inline-flex", alignItems:"center", gap:6, whiteSpace:"nowrap" },
  btnExport:{ background:C.greenBg, color:C.green, border:`1px solid ${C.greenBorder}`, borderRadius:8, padding:"8px 14px", cursor:"pointer", fontSize:13, fontWeight:700, display:"inline-flex", alignItems:"center", gap:7 },
  btnDanger:{ background:"transparent", color:C.red, border:`1px solid ${C.red}33`, borderRadius:8, padding:"3px 9px", cursor:"pointer", fontSize:12 },
  table:{ width:"100%", borderCollapse:"collapse", fontSize:13 },
  th:{ textAlign:"left", padding:"8px 11px", borderBottom:`1px solid ${C.border}`, color:C.textMuted, fontSize:11, fontWeight:600, textTransform:"uppercase", letterSpacing:.5, whiteSpace:"nowrap" },
  td:{ padding:"8px 11px", borderBottom:`1px solid ${C.borderFaint}`, color:"#c8cdd6", maxWidth:180, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" },
  badge:(col)=>({ background:col+"22", color:col, padding:"2px 8px", borderRadius:100, fontSize:11, fontWeight:600, display:"inline-block", whiteSpace:"nowrap" }),
  inp:{ width:"100%", background:C.bg2, border:`1px solid ${C.border}`, borderRadius:8, padding:"8px 11px", color:C.text, fontSize:13, boxSizing:"border-box", outline:"none" },
  sel:{ width:"100%", background:C.bg2, border:`1px solid ${C.border}`, borderRadius:8, padding:"8px 11px", color:C.text, fontSize:13, boxSizing:"border-box" },
  ta:{ width:"100%", background:C.bg2, border:`1px solid ${C.border}`, borderRadius:8, padding:"8px 11px", color:C.text, fontSize:13, boxSizing:"border-box", resize:"vertical", minHeight:70 },
  lbl:{ fontSize:12, color:C.textMuted, marginBottom:3, display:"block", fontWeight:500 },
  formGrid:{ display:"grid", gridTemplateColumns:"repeat(auto-fill,minmax(250px,1fr))", gap:12 },
  secHead:{ fontSize:10, fontWeight:700, color:"#6b7280", textTransform:"uppercase", letterSpacing:1.2, padding:"12px 0 7px", borderBottom:`1px solid ${C.border}`, marginBottom:10, marginTop:4 },
  overlay:{ position:"fixed", inset:0, background:"rgba(0,0,0,.80)", zIndex:1000, display:"flex", alignItems:"flex-start", justifyContent:"center", padding:"18px 10px", overflowY:"auto" },
  modalBox:{ background:C.bg1, border:`1px solid ${C.border}`, borderRadius:16, width:"100%", maxWidth:880, padding:26, marginBottom:22 },
  toast:{ position:"fixed", bottom:22, right:22, background:C.greenBg, border:`1px solid ${C.greenBorder}`, borderRadius:10, padding:"11px 16px", color:C.green, fontSize:13, fontWeight:600, zIndex:3000, maxWidth:340 },
  toastErr:{ position:"fixed", bottom:22, right:22, background:"#2e1a1a", border:"1px solid #ef444444", borderRadius:10, padding:"11px 16px", color:"#fca5a5", fontSize:13, fontWeight:600, zIndex:3000, maxWidth:340 },
  searchBar:{ background:C.bg2, border:`1px solid ${C.border}`, borderRadius:8, padding:"8px 13px", color:C.text, fontSize:13, outline:"none" },
  chip:(on,col)=>({ background:on?col+"22":"transparent", border:`1px solid ${on?col:C.border}`, color:on?col:C.textMuted, borderRadius:100, padding:"4px 11px", fontSize:12, cursor:"pointer", fontWeight:on?600:400, whiteSpace:"nowrap" }),
};

// ─── Field Definitions ────────────────────────────────────────────────────────
const IMMIGRATION_FIELDS = [
  { key:"fullNameGiven",    label:"Given Name",              section:"Personal Information" },
  { key:"fullNameFamily",   label:"Family Name",             section:"Personal Information" },
  { key:"middleName",       label:"Middle Name",             section:"Personal Information" },
  { key:"dateOfBirth",      label:"Date of Birth",           type:"date",   section:"Personal Information" },
  { key:"gender",           label:"Gender",                  type:"select", options:["Male","Female","Non-binary","Prefer not to say"], section:"Personal Information" },
  { key:"nationality",      label:"Nationality",             section:"Personal Information" },
  { key:"maritalStatus",    label:"Marital Status",          type:"select", options:["Single","Married","Divorced","Widowed","Civil Partnership"], section:"Personal Information" },
  { key:"nationalInsuranceNumber", label:"NI Number",        section:"Personal Information" },
  { key:"email",            label:"Email Address",           type:"email",  section:"Personal Information" },
  { key:"phone",            label:"Phone Number",            section:"Personal Information" },
  { key:"currentAddress",   label:"Current Address",         type:"textarea", section:"Personal Information" },
  { key:"countryOfResidence", label:"Country of Residence",  section:"Personal Information" },
  { key:"passportNumber",   label:"Passport Number",         section:"Passport Details" },
  { key:"passportIssueDate",label:"Passport Issue Date",     type:"date",   section:"Passport Details" },
  { key:"passportExpiryDate",label:"Passport Expiry Date",   type:"date",   section:"Passport Details" },
  { key:"passportIssuingCountry", label:"Passport Issuing Country", section:"Passport Details" },
  { key:"brpNumber",        label:"BRP Number",              section:"Passport Details" },
  { key:"brpExpiryDate",    label:"BRP Expiry Date",         type:"date",   section:"Passport Details" },
  { key:"visaType",         label:"Visa Type",               section:"Visa Information" },
  { key:"visaApplicationNumber", label:"Application Number", section:"Visa Information" },
  { key:"applicationStatus",label:"Application Status",      type:"select", options:["Pending","Submitted","Under Review","Approved","Refused","Withdrawn"], section:"Visa Information" },
  { key:"visaStartDate",    label:"Visa Start Date",         type:"date",   section:"Visa Information" },
  { key:"visaExpiryDate",   label:"Visa Expiry Date",        type:"date",   section:"Visa Information" },
  { key:"immigrationStatus",label:"Immigration Status",      section:"Visa Information" },
  { key:"cosNumber",        label:"CoS Number",              section:"Sponsorship & Employment" },
  { key:"sponsorName",      label:"Sponsor Name",            section:"Sponsorship & Employment" },
  { key:"jobTitle",         label:"Job Title",               section:"Sponsorship & Employment" },
  { key:"salaryAnnual",     label:"Salary (Annual)",         type:"number", section:"Sponsorship & Employment" },
  { key:"employmentStartDate",label:"Employment Start Date", type:"date",   section:"Sponsorship & Employment" },
  { key:"englishTestType",  label:"English Test Type",       type:"select", options:["IELTS","PTE","TOEFL","OET","Cambridge","Other"], section:"Education & Language" },
  { key:"englishTestScore", label:"English Test Score",      section:"Education & Language" },
  { key:"institutionName",  label:"Institution Name",        section:"Education & Language" },
  { key:"availableFunds",   label:"Available Funds",         type:"number", section:"Financial Information" },
  { key:"ukAddress",        label:"UK Address",              type:"textarea", section:"UK Accommodation" },
  { key:"accommodationType",label:"Accommodation Type",      type:"select", options:["Owned","Rented","Provided"], section:"UK Accommodation" },
  { key:"spouseName",       label:"Spouse/Partner Name",     section:"Dependants" },
  { key:"entryDateUK",      label:"Entry Date to UK",        type:"date",   section:"Travel History" },
  { key:"overstayHistory",  label:"Overstay History",        type:"select", options:["Yes","No"], section:"Travel History" },
  { key:"documentVerified", label:"Document Verified",       type:"select", options:["Yes","No"], section:"Compliance" },
  { key:"visaExpiryReminderDate", label:"Visa Expiry Reminder", type:"date", section:"Alerts & Compliance" },
  { key:"complianceAlertFlag", label:"Compliance Alert",     type:"select", options:["Yes","No"], section:"Alerts & Compliance" },
  { key:"gdprConsent",      label:"GDPR Consent",            type:"select", options:["Yes","No"], section:"Declarations" },
];

const STUDENT_FIELDS = [
  { key:"studentId",        label:"Student ID",              section:"Student Identity" },
  { key:"firstName",        label:"First Name",              section:"Personal Information" },
  { key:"lastName",         label:"Last Name",               section:"Personal Information" },
  { key:"middleName",       label:"Middle Name",             section:"Personal Information" },
  { key:"dateOfBirth",      label:"Date of Birth",           type:"date",   section:"Personal Information" },
  { key:"gender",           label:"Gender",                  type:"select", options:["Male","Female","Non-binary","Prefer not to say"], section:"Personal Information" },
  { key:"nationality",      label:"Nationality",             section:"Personal Information" },
  { key:"email",            label:"Email Address",           type:"email",  section:"Contact Information" },
  { key:"phone",            label:"Phone Number",            section:"Contact Information" },
  { key:"currentAddressLine1", label:"Current Address",      section:"Contact Information" },
  { key:"city",             label:"City",                    section:"Contact Information" },
  { key:"postcode",         label:"Postcode",                section:"Contact Information" },
  { key:"countryOfResidence", label:"Country of Residence",  section:"Contact Information" },
  { key:"passportNumber",   label:"Passport Number",         section:"Immigration Details" },
  { key:"passportExpiryDate", label:"Passport Expiry Date",  type:"date",   section:"Immigration Details" },
  { key:"visaType",         label:"Visa Type (Student Route)", section:"Immigration Details" },
  { key:"visaExpiryDate",   label:"Visa Expiry Date",        type:"date",   section:"Immigration Details" },
  { key:"brpNumber",        label:"BRP Number",              section:"Immigration Details" },
  { key:"immigrationStatus",label:"Immigration Status",      section:"Immigration Details" },
  { key:"casNumber",        label:"CAS Number",              section:"Course & Enrolment" },
  { key:"institutionName",  label:"Institution Name",        section:"Course & Enrolment" },
  { key:"courseName",       label:"Course Name",             section:"Course & Enrolment" },
  { key:"courseLevel",      label:"Course Level",            type:"select", options:["UG","PG","PhD","Foundation","HND","Other"], section:"Course & Enrolment" },
  { key:"modeOfStudy",      label:"Mode of Study",           type:"select", options:["Full-time","Part-time"], section:"Course & Enrolment" },
  { key:"courseStartDate",  label:"Course Start Date",       type:"date",   section:"Course & Enrolment" },
  { key:"courseEndDate",    label:"Course End Date",         type:"date",   section:"Course & Enrolment" },
  { key:"enrollmentStatus", label:"Enrollment Status",       type:"select", options:["Active","Deferred","Withdrawn","Completed","Suspended"], section:"Course & Enrolment" },
  { key:"englishTestType",  label:"English Test Type",       type:"select", options:["IELTS","PTE","TOEFL","OET","Cambridge","Other"], section:"Academic Background" },
  { key:"englishTestScore", label:"English Test Score",      section:"Academic Background" },
  { key:"tuitionFeeAmount", label:"Tuition Fee Amount",      type:"number", section:"Finance" },
  { key:"tuitionFeePaid",   label:"Tuition Fee Paid",        type:"number", section:"Finance" },
  { key:"fundingSource",    label:"Funding Source",          type:"select", options:["Self","Sponsor","Loan","Scholarship"], section:"Finance" },
  { key:"emergencyContactName", label:"Emergency Contact Name", section:"Emergency Contact" },
  { key:"emergencyContactPhone", label:"Emergency Contact Phone", section:"Emergency Contact" },
  { key:"attendanceRecord", label:"Attendance Record (%)",   type:"number", section:"Academic Monitoring" },
  { key:"gdprConsent",      label:"GDPR Consent",            type:"select", options:["Yes","No"], section:"Declarations" },
];

const LEAD_FIELDS = [
  { key:"leadId",           label:"Lead ID",                 section:"Lead Information" },
  { key:"leadSource",       label:"Lead Source",             type:"select", options:["Website","Referral","Walk-in","Social Media","Agent","Event","Other"], section:"Lead Information" },
  { key:"leadStatus",       label:"Lead Status",             type:"select", options:["New","Contacted","Qualified","Converted","Closed"], section:"Lead Information" },
  { key:"leadPriority",     label:"Lead Priority",           type:"select", options:["High","Medium","Low"], section:"Lead Information" },
  { key:"firstName",        label:"First Name",              section:"Personal Details" },
  { key:"lastName",         label:"Last Name",               section:"Personal Details" },
  { key:"dateOfBirth",      label:"Date of Birth",           type:"date",   section:"Personal Details" },
  { key:"gender",           label:"Gender",                  type:"select", options:["Male","Female","Non-binary","Prefer not to say"], section:"Personal Details" },
  { key:"nationality",      label:"Nationality",             section:"Personal Details" },
  { key:"countryOfResidence", label:"Country of Residence",  section:"Personal Details" },
  { key:"email",            label:"Email Address",           type:"email",  section:"Contact Details" },
  { key:"phone",            label:"Phone Number",            section:"Contact Details" },
  { key:"whatsappNumber",   label:"WhatsApp Number",         section:"Contact Details" },
  { key:"preferredContactMethod", label:"Preferred Contact", type:"select", options:["Call","Email","WhatsApp"], section:"Contact Details" },
  { key:"interestedService",label:"Interested Service",      type:"select", options:["Study Abroad","Work Visa","PR","Family Visa","Other"], section:"Service Interest" },
  { key:"preferredDestinationCountry", label:"Destination Country", section:"Service Interest" },
  { key:"urgencyLevel",     label:"Urgency Level",           type:"select", options:["Immediate","3 Months","6 Months","1 Year"], section:"Service Interest" },
  { key:"currentQualification", label:"Current Qualification", section:"Education Background" },
  { key:"englishTestStatus",label:"English Test Status",     type:"select", options:["Not Taken","Planned","Completed"], section:"English Proficiency" },
  { key:"previousVisaRefusal", label:"Previous Visa Refusal", type:"select", options:["Yes","No"], section:"Visa History" },
  { key:"counsellingNotes", label:"Counselling Notes",       type:"textarea", section:"Follow-up" },
  { key:"followUpDate",     label:"Follow-up Date",          type:"date",   section:"Follow-up" },
  { key:"nextAction",       label:"Next Action",             type:"textarea", section:"Follow-up" },
  { key:"gdprConsent",      label:"GDPR Consent",            type:"select", options:["Yes","No"], section:"GDPR & Consent" },
];

const EMPLOYER_FIELDS = [
  { key:"employerId",       label:"Employer ID",             section:"Company Information" },
  { key:"companyName",      label:"Company Name (Legal)",    section:"Company Information" },
  { key:"tradingName",      label:"Trading Name",            section:"Company Information" },
  { key:"companyRegistrationNumber", label:"CRN",            section:"Company Information" },
  { key:"industryType",     label:"Industry Type",           section:"Company Information" },
  { key:"businessType",     label:"Business Type",           type:"select", options:["Ltd","PLC","Sole Trader","Partnership","LLP","Other"], section:"Company Information" },
  { key:"registeredAddressLine1", label:"Registered Address", section:"Registered Address" },
  { key:"registeredCity",   label:"City",                    section:"Registered Address" },
  { key:"registeredPostcode", label:"Postcode",              section:"Registered Address" },
  { key:"registeredCountry",label:"Country",                 section:"Registered Address" },
  { key:"primaryContactName",label:"Primary Contact Name",   section:"Contacts" },
  { key:"primaryContactEmail", label:"Primary Contact Email", type:"email", section:"Contacts" },
  { key:"primaryContactPhone", label:"Primary Contact Phone", section:"Contacts" },
  { key:"sponsorLicenceNumber", label:"Sponsor Licence No.", section:"Sponsorship" },
  { key:"sponsorLicenceType", label:"Licence Type",          type:"select", options:["Worker","Temporary Worker","Both"], section:"Sponsorship" },
  { key:"sponsorLicenceRating", label:"Licence Rating",      type:"select", options:["A","B","Pending","Suspended","Revoked"], section:"Sponsorship" },
  { key:"licenceExpiryDate",label:"Licence Expiry Date",     type:"date",   section:"Sponsorship" },
  { key:"rightToSponsorStatus", label:"Right to Sponsor",    type:"select", options:["Active","Suspended","Revoked"], section:"Sponsorship" },
  { key:"jobRoleTitle",     label:"Job Role Title",          section:"Vacancy Details" },
  { key:"salaryOfferedAnnual", label:"Salary Offered",       type:"number", section:"Vacancy Details" },
  { key:"employmentType",   label:"Employment Type",         type:"select", options:["Permanent","Contract","Temporary"], section:"Vacancy Details" },
  { key:"vacancyStatus",    label:"Vacancy Status",          type:"select", options:["Open","Closed","On Hold"], section:"Vacancy Details" },
  { key:"paymentStatus",    label:"Payment Status",          type:"select", options:["Pending","Paid","Overdue"], section:"Financial" },
  { key:"employerStatus",   label:"Employer Status",         type:"select", options:["Active","Inactive","Blacklisted"], section:"Status" },
  { key:"gdprConsent",      label:"GDPR Consent",            type:"select", options:["Yes","No"], section:"Legal" },
];

const DOC_CATEGORIES = {
  immigration:["Passport","BRP Card","Visa Documents","CoS/Sponsorship","Bank Statements","Employment Docs","English Test","Accommodation","Travel History","Other"],
  student:    ["Passport","Visa/BRP","CAS Letter","Offer Letter","Academic Transcripts","English Test","Bank Statements","Accommodation","Other"],
  lead:       ["ID Document","Passport","CV/Resume","Qualification Certificates","Other"],
  employer:   ["Company Registration","Sponsor Licence","Compliance Docs","Contracts","Financial Docs","Other"],
};

const MODULES = [
  { id:"immigration", label:"Immigration & Visa",  icon:"✈",  fields:IMMIGRATION_FIELDS, color:"#1a6abf",
    nameField:r=>`${r.fullNameGiven||""} ${r.fullNameFamily||""}`.trim()||"Unnamed",
    filterFields:["applicationStatus","nationality","immigrationStatus"],
  },
  { id:"student",     label:"Student Management",  icon:"🎓", fields:STUDENT_FIELDS,     color:"#0d9a75",
    nameField:r=>`${r.firstName||""} ${r.lastName||""}`.trim()||"Unnamed",
    filterFields:["enrollmentStatus","courseLevel","nationality"],
  },
  { id:"lead",        label:"Lead Management",     icon:"📋", fields:LEAD_FIELDS,        color:"#7c3aed",
    nameField:r=>`${r.firstName||""} ${r.lastName||""}`.trim()||"Unnamed",
    filterFields:["leadStatus","leadPriority","interestedService"],
  },
  { id:"employer",    label:"Employer Management", icon:"🏢", fields:EMPLOYER_FIELDS,    color:"#b45309",
    nameField:r=>r.companyName||"Unnamed",
    filterFields:["employerStatus","businessType","vacancyStatus"],
  },
];

// ─── Sample email inbox data ──────────────────────────────────────────────────
const SAMPLE_EMAILS = [
  { id:1, from:"Ahmed Al-Rashidi", email:"ahmed.alrashidi@gmail.com", subject:"Urgent: My visa extension application status", body:"Dear GuidancePlusNI,\n\nI submitted my Skilled Worker visa extension application three weeks ago and I am very worried as I have not received any update. My current visa expires in 45 days and I need to know if there is anything I need to do urgently. My application reference number is HO/2024/SW/88821.\n\nPlease advise as soon as possible.\n\nKind regards,\nAhmed Al-Rashidi", received:"2025-01-15T09:23:00", category:"Urgent", read:false },
  { id:2, from:"Priya Sharma", email:"priya.sharma.uk@outlook.com", subject:"Documents needed for Student visa", body:"Hello,\n\nI am applying for a Student visa to study an MSc in Data Science at Ulster University. I was hoping you could guide me on which documents I need to prepare. I have my CAS number already.\n\nAlso, can I book a consultation with one of your advisors?\n\nThank you,\nPriya Sharma", received:"2025-01-15T10:45:00", category:"Enquiry", read:false },
  { id:3, from:"Patrick O'Brien", email:"pobrien@techsolutionsni.com", subject:"Sponsor licence renewal - urgent assistance", body:"To whom it may concern,\n\nOur company TechSolutions NI Ltd has a sponsor licence that is due for renewal in 6 weeks. We have had some staff changes and I am not certain all our compliance documents are in order.\n\nCould you advise on the renewal process and what documentation we need? We currently sponsor 4 workers.\n\nMany thanks,\nPatrick O'Brien\nHR Director, TechSolutions NI Ltd", received:"2025-01-14T14:30:00", category:"Employer", read:true },
  { id:4, from:"Maria Santos", email:"mariasantos1994@yahoo.com", subject:"Question about ILR application requirements", body:"Hi,\n\nI have been living and working in the UK for 5 years on a Skilled Worker visa. I understand I may now be eligible to apply for Indefinite Leave to Remain.\n\nCould you let me know what documents and evidence I need to gather? I want to make sure I have everything ready before booking an appointment.\n\nThank you so much,\nMaria Santos", received:"2025-01-14T11:00:00", category:"Enquiry", read:true },
  { id:5, from:"James Nwachukwu", email:"j.nwachukwu@nhs.net", subject:"BRP card not received - what should I do?", body:"Good morning,\n\nMy visa was approved 3 weeks ago but I still have not received my BRP card. I was told to collect it from the post office but when I went they said nothing was there.\n\nI am concerned as I need to travel for work next month. Please can you advise on the next steps?\n\nRegards,\nJames Nwachukwu", received:"2025-01-13T08:15:00", category:"Urgent", read:true },
  { id:6, from:"Wei Chen", email:"weichen.belfast@gmail.com", subject:"Family visa - bringing spouse to UK", body:"Dear team,\n\nI currently hold a Skilled Worker visa and I would like to bring my spouse and our 6-year-old son to join me in the UK. Could you advise on the family dependant visa application process and the financial requirements I would need to meet?\n\nMany thanks,\nWei Chen", received:"2025-01-12T16:00:00", category:"Family", read:true },
];

// ─── Helpers ──────────────────────────────────────────────────────────────────
function Toast({ msg, err, onDone }) {
  useEffect(() => { const t = setTimeout(onDone, 4000); return () => clearTimeout(t); }, []);
  return <div style={err ? S.toastErr : S.toast}>{msg}</div>;
}

function ConfirmModal({ message, onConfirm, onCancel }) {
  return (
    <div style={S.overlay}>
      <div style={{...S.modalBox, maxWidth:360, marginTop:160}}>
        <h3 style={{color:"#fff",margin:"0 0 8px",fontSize:16}}>Confirm Delete</h3>
        <p style={{color:C.textMuted,fontSize:14,margin:"0 0 18px"}}>{message||"This cannot be undone."}</p>
        <div style={{display:"flex",gap:10}}>
          <button style={{...S.btnSecondary,flex:1,justifyContent:"center"}} onClick={onCancel}>Cancel</button>
          <button style={{...S.btnPrimary(C.red),flex:1,justifyContent:"center"}} onClick={onConfirm}>Delete</button>
        </div>
      </div>
    </div>
  );
}
const cleanDateValue = (value) => {
  if (!value) return "";

  if (typeof value === "string") {
    // Imported Excel date becomes: 2003-02-10T18:29:50.000Z
    if (value.includes("T")) {
      const d = new Date(value);
      d.setUTCDate(d.getUTCDate() + 1);

      const y = d.getUTCFullYear();
      const m = String(d.getUTCMonth() + 1).padStart(2, "0");
      const day = String(d.getUTCDate()).padStart(2, "0");

      return `${y}-${m}-${day}`;
    }

    // Excel visible format: 11-02-2003
    const match = value.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
    if (match) {
      const [, dd, mm, yyyy] = match;
      return `${yyyy}-${mm.padStart(2, "0")}-${dd.padStart(2, "0")}`;
    }

    return value;
  }

  return value;
};

const displayValue = (f, value) => {
  if (!value) return "—";
  if (f.type === "date") return cleanDateValue(value);
  return String(value);
};

function FieldInput({ f, value, onChange }) {
  if (f.type==="textarea") return <textarea style={S.ta} value={value||""} onChange={e=>onChange(e.target.value)} />;
  if (f.type==="select") return (
    <select style={S.sel} value={value||""} onChange={e=>onChange(e.target.value)}>
      <option value="">— Select —</option>
      {f.options.map(o=><option key={o}>{o}</option>)}
    </select>
  );
  if (f.type === "date") {
  return (
    <input
      style={S.inp}
      type="date"
      value={cleanDateValue(value)}
      onChange={e => onChange(e.target.value)}
    />
  );
}

return <input style={S.inp} type={f.type||"text"} value={value||""} onChange={e=>onChange(e.target.value)} />;
}

function RecordModal({ mod, record, onSave, onClose }) {
  const [form, setForm] = useState(record ? {...record} : {});
  const sections = [...new Set(mod.fields.map(f=>f.section))];
  const set = (k,v) => setForm(p=>({...p,[k]:v}));
  const doSave = () => onSave({ ...form, _id: record?._id || Date.now() });
  return (
    <div style={S.overlay} onClick={e=>{ if(e.target===e.currentTarget) onClose(); }}>
      <div style={S.modalBox}>
        <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:18,flexWrap:"wrap",gap:10}}>
          <div>
            <h2 style={{margin:0,color:"#fff",fontSize:17}}>{record?"Edit Record":"New Record"}</h2>
            <p style={{margin:"3px 0 0",color:C.textMuted,fontSize:13}}>{mod.label}</p>
          </div>
          <div style={{display:"flex",gap:8}}>
            <button style={S.btnSecondary} onClick={onClose}>Cancel</button>
            <button style={S.btnPrimary(mod.color)} onClick={doSave}>Save Record</button>
          </div>
        </div>
        {sections.map(sec=>(
          <div key={sec}>
            <div style={S.secHead}>{sec}</div>
            <div style={S.formGrid}>
              {mod.fields.filter(f=>f.section===sec).map(f=>(
                <div key={f.key}>
                  <label style={S.lbl}>{f.label}</label>
                  <FieldInput f={f} value={form[f.key]} onChange={v=>set(f.key,v)} />
                </div>
              ))}
            </div>
          </div>
        ))}
        <div style={{marginTop:20,display:"flex",justifyContent:"flex-end",gap:10}}>
          <button style={S.btnSecondary} onClick={onClose}>Cancel</button>
          <button style={S.btnPrimary(mod.color)} onClick={doSave}>Save Record</button>
        </div>
      </div>
    </div>
  );
}

// ─── Document Manager ─────────────────────────────────────────────────────────
function DocumentManager({ clientId, moduleId, modColor, clientName }) {
  const DOC_KEY = `crm_docs_${moduleId}_${clientId}`;
  const [docs, setDocs] = useState(() => { try { return JSON.parse(localStorage.getItem(DOC_KEY)||"[]"); } catch { return []; } });
  const [uploading, setUploading] = useState(false);
  const [editDoc, setEditDoc] = useState(null);
  const [confirmDocId, setConfirmDocId] = useState(null);
  const [toast, setToast] = useState(null);
  const [selCategory, setSelCategory] = useState("");
  const [selNote, setSelNote] = useState("");
  const fileRef = useRef();
  const cats = DOC_CATEGORIES[moduleId] || ["Documents","Other"];

  const persist = d => {
    setDocs(d);
    try { localStorage.setItem(DOC_KEY, JSON.stringify(d.map(({data,...r})=>r))); } catch(e) { console.warn("localStorage full",e); }
  };

  const handleFiles = files => {
    if (!files.length) return;
    setUploading(true);
    const category = selCategory || cats[0];
    Promise.all(Array.from(files).map(file => new Promise((res,rej) => {
      const reader = new FileReader();
      reader.onload = e => {
        const id = `${Date.now()}_${Math.random().toString(36).slice(2)}`;
        FILE_STORE.set(id, e.target.result);
        res({ _id:id, name:file.name, size:file.size, type:file.type, category, note:selNote, uploadedAt:new Date().toISOString(), data:e.target.result });
      };
      reader.onerror = rej;
      reader.readAsDataURL(file);
    }))).then(newDocs => {
      persist([...docs, ...newDocs]);
      setUploading(false); setSelNote("");
      setToast({ msg:`✅ ${newDocs.length} file(s) uploaded`, err:false });
      if (fileRef.current) fileRef.current.value = "";
    }).catch(() => { setUploading(false); setToast({ msg:"❌ Upload failed", err:true }); });
  };

  const deleteDoc = id => { FILE_STORE.delete(id); persist(docs.filter(d=>d._id!==id)); setConfirmDocId(null); setToast({ msg:"🗑 Deleted", err:false }); };
  const saveEdit  = () => { persist(docs.map(d=>d._id===editDoc._id?editDoc:d)); setEditDoc(null); setToast({ msg:"✅ Updated", err:false }); };

  const downloadDoc = doc => {
    try {
      const dataURL = FILE_STORE.get(doc._id) || doc.data;
      if (!dataURL) { setToast({ msg:"⚠ File unavailable — please re-upload.", err:true }); return; }
      const [hdr, b64] = dataURL.split(",");
      const mime = hdr.match(/:(.*?);/)?.[1] || "application/octet-stream";
      const bin = atob(b64);
      const bytes = new Uint8Array(bin.length);
      for (let i=0; i<bin.length; i++) bytes[i] = bin.charCodeAt(i);
      const url = URL.createObjectURL(new Blob([bytes], { type:mime }));
      const a = document.createElement("a");
      a.href = url; a.download = doc.name||"download";
      document.body.appendChild(a); a.click(); document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 10000);
    } catch(e) { setToast({ msg:"❌ Download failed", err:true }); }
  };

  const fmtSize = b => b<1024?b+"B":b<1048576?(b/1024).toFixed(1)+"KB":(b/1048576).toFixed(1)+"MB";
  const fmtDate = s => s ? new Date(s).toLocaleDateString("en-GB",{day:"2-digit",month:"short",year:"numeric"}) : "—";
  const fileIcon = t => !t?"📄":t.startsWith("image/")?"🖼":t==="application/pdf"?"📕":t.includes("word")?"📝":t.includes("sheet")||t.includes("excel")?"📊":"📄";
  const grouped  = cats.reduce((acc,cat)=>{ const d=docs.filter(x=>x.category===cat); if(d.length) acc[cat]=d; return acc; }, {});

  return (
    <div>
      {toast && <Toast msg={toast.msg} err={toast.err} onDone={()=>setToast(null)} />}
      {confirmDocId && <ConfirmModal message="Delete this document?" onConfirm={()=>deleteDoc(confirmDocId)} onCancel={()=>setConfirmDocId(null)} />}
      {editDoc && (
        <div style={S.overlay} onClick={e=>{ if(e.target===e.currentTarget) setEditDoc(null); }}>
          <div style={{...S.modalBox,maxWidth:460,marginTop:120}}>
            <h3 style={{color:"#fff",margin:"0 0 18px",fontSize:15}}>Edit Document</h3>
            <div style={{marginBottom:12}}><label style={S.lbl}>File Name</label><input style={S.inp} value={editDoc.name} onChange={e=>setEditDoc(p=>({...p,name:e.target.value}))} /></div>
            <div style={{marginBottom:12}}><label style={S.lbl}>Category</label>
              <select style={S.sel} value={editDoc.category} onChange={e=>setEditDoc(p=>({...p,category:e.target.value}))}>
                {cats.map(c=><option key={c}>{c}</option>)}
              </select>
            </div>
            <div style={{marginBottom:18}}><label style={S.lbl}>Notes</label><textarea style={S.ta} value={editDoc.note||""} onChange={e=>setEditDoc(p=>({...p,note:e.target.value}))} /></div>
            <div style={{display:"flex",gap:8,justifyContent:"flex-end"}}>
              <button style={S.btnSecondary} onClick={()=>setEditDoc(null)}>Cancel</button>
              <button style={S.btnPrimary(modColor)} onClick={saveEdit}>Save</button>
            </div>
          </div>
        </div>
      )}

      <div style={{...S.card,marginBottom:14}}>
        <div style={{fontSize:13,fontWeight:700,color:"#fff",marginBottom:12}}>📎 Upload Documents</div>
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginBottom:10}}>
          <div><label style={S.lbl}>Category</label>
            <select style={S.sel} value={selCategory} onChange={e=>setSelCategory(e.target.value)}>
              {cats.map(c=><option key={c} value={c}>{c}</option>)}
            </select>
          </div>
          <div><label style={S.lbl}>Note (optional)</label>
            <input style={S.inp} value={selNote} onChange={e=>setSelNote(e.target.value)} placeholder="e.g. Expires Jan 2029" />
          </div>
        </div>
        <div onDrop={e=>{e.preventDefault();handleFiles(e.dataTransfer.files);}} onDragOver={e=>e.preventDefault()}
          onClick={()=>fileRef.current?.click()}
          style={{border:`2px dashed ${modColor}55`,borderRadius:10,padding:"22px 14px",textAlign:"center",cursor:"pointer",background:modColor+"0a"}}
          onMouseEnter={e=>e.currentTarget.style.background=modColor+"18"} onMouseLeave={e=>e.currentTarget.style.background=modColor+"0a"}>
          <div style={{fontSize:28,marginBottom:6}}>☁</div>
          <div style={{color:"#fff",fontSize:13,fontWeight:600,marginBottom:3}}>{uploading?"Uploading…":"Click or drag & drop files here"}</div>
          <div style={{color:C.textMuted,fontSize:12}}>PDF, Word, Excel, Images — any type accepted</div>
          <input ref={fileRef} type="file" multiple style={{display:"none"}} onChange={e=>handleFiles(e.target.files)} />
        </div>
      </div>

      {docs.length===0
        ? <div style={{textAlign:"center",padding:"28px 0",color:C.textFaint,fontSize:13}}>No documents uploaded yet for {clientName}.</div>
        : Object.entries(grouped).map(([cat,catDocs])=>(
          <div key={cat} style={{...S.card,marginBottom:10}}>
            <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:10}}>
              <span style={S.badge(modColor)}>{cat}</span>
              <span style={{color:C.textFaint,fontSize:12}}>{catDocs.length} file(s)</span>
            </div>
            {catDocs.map(doc=>(
              <div key={doc._id} style={{display:"flex",alignItems:"center",gap:10,padding:"9px 11px",background:C.bg2,borderRadius:8,border:`1px solid ${C.border}`,marginBottom:6}}>
                <span style={{fontSize:20,flexShrink:0}}>{fileIcon(doc.type)}</span>
                <div style={{flex:1,minWidth:0}}>
                  <div style={{color:"#fff",fontSize:13,fontWeight:600,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap"}}>{doc.name}</div>
                  <div style={{color:C.textMuted,fontSize:11,marginTop:2}}>{fmtSize(doc.size)} · {fmtDate(doc.uploadedAt)}{doc.note&&<> · <span style={{color:C.textFaint}}>{doc.note}</span></>}</div>
                </div>
                <div style={{display:"flex",gap:5,flexShrink:0}}>
                  <button style={{...S.btnSecondary,padding:"3px 9px",fontSize:12}} onClick={()=>downloadDoc(doc)}>⬇ Download</button>
                  <button style={{...S.btnSecondary,padding:"3px 9px",fontSize:12}} onClick={()=>setEditDoc({...doc})}>✏</button>
                  <button style={S.btnDanger} onClick={()=>setConfirmDocId(doc._id)}>🗑</button>
                </div>
              </div>
            ))}
          </div>
        ))
      }
    </div>
  );
}

// ─── Client Dashboard ─────────────────────────────────────────────────────────
function ClientDashboard({ mod, record, onBack, onUpdate, onDelete }) {
  const [tab, setTab] = useState("overview");
  const [editing, setEditing] = useState(false);
  const [confirmDel, setConfirmDel] = useState(false);
  const [toast, setToast] = useState(null);
  const sections = [...new Set(mod.fields.map(f=>f.section))];
  const clientName = mod.nameField(record);
  const DOC_KEY = `crm_docs_${mod.id}_${record._id}`;
  const [docTotal, setDocTotal] = useState(() => { try { return JSON.parse(localStorage.getItem(DOC_KEY)||"[]").length; } catch { return 0; } });
  useEffect(() => { try { setDocTotal(JSON.parse(localStorage.getItem(DOC_KEY)||"[]").length); } catch {} }, [tab]);
  const filled = mod.fields.filter(f=>record[f.key]);
  const pct = Math.round((filled.length/mod.fields.length)*100);
  const tabs = [
    {id:"overview",label:"Overview",icon:"👁"},
    {id:"details",label:"Full Details",icon:"📋"},
    {id:"documents",label:`Documents (${docTotal})`,icon:"📁"},
  ];
  return (
    <div style={S.content}>
      {toast && <Toast msg={toast.msg} err={toast.err} onDone={()=>setToast(null)} />}
      {confirmDel && <ConfirmModal message={`Delete ${clientName}? All data will be removed.`} onConfirm={()=>onDelete(record._id)} onCancel={()=>setConfirmDel(false)} />}
      {editing && <RecordModal mod={mod} record={record} onSave={updated=>{onUpdate(updated);setEditing(false);setToast({msg:"✅ Record updated",err:false});}} onClose={()=>setEditing(false)} />}

      <div style={{...S.card,borderTop:`3px solid ${mod.color}`,marginBottom:14}}>
        <div style={{display:"flex",alignItems:"flex-start",justifyContent:"space-between",flexWrap:"wrap",gap:12}}>
          <div style={{display:"flex",alignItems:"center",gap:14}}>
            <div style={{width:52,height:52,borderRadius:12,background:mod.color+"22",border:`2px solid ${mod.color}44`,display:"flex",alignItems:"center",justifyContent:"center",fontSize:24,flexShrink:0}}>{mod.icon}</div>
            <div>
              <div style={{fontSize:21,fontWeight:800,color:"#fff"}}>{clientName}</div>
              <div style={{color:C.textMuted,fontSize:12,marginTop:2}}>
                <span style={S.badge(mod.color)}>{mod.label}</span>
                {record.email&&<> · ✉ {record.email}</>}
                {record.phone&&<> · 📞 {record.phone}</>}
              </div>
            </div>
          </div>
          <div style={{display:"flex",gap:7,flexWrap:"wrap"}}>
            <button style={S.btnSecondary} onClick={onBack}>← Back</button>
            <button style={S.btnPrimary(mod.color)} onClick={()=>setEditing(true)}>✏ Edit</button>
            <button style={{...S.btnDanger,padding:"8px 13px",fontSize:13}} onClick={()=>setConfirmDel(true)}>🗑 Delete</button>
          </div>
        </div>
        <div style={{marginTop:14}}>
          <div style={{display:"flex",justifyContent:"space-between",marginBottom:4}}>
            <span style={{color:C.textMuted,fontSize:11,fontWeight:600,textTransform:"uppercase",letterSpacing:.5}}>Profile Completion</span>
            <span style={{color:"#fff",fontSize:11,fontWeight:700}}>{pct}%</span>
          </div>
          <div style={{height:4,background:C.bg2,borderRadius:4}}><div style={{height:"100%",width:`${pct}%`,background:mod.color,borderRadius:4}} /></div>
          <div style={{color:C.textFaint,fontSize:11,marginTop:3}}>{filled.length} of {mod.fields.length} fields · {docTotal} document(s)</div>
        </div>
      </div>

      <div style={{display:"flex",gap:4,marginBottom:14}}>
        {tabs.map(t=>(
          <button key={t.id} onClick={()=>setTab(t.id)} style={{background:tab===t.id?mod.color+"22":"transparent",border:`1px solid ${tab===t.id?mod.color:C.border}`,color:tab===t.id?"#fff":C.textMuted,borderRadius:8,padding:"7px 14px",cursor:"pointer",fontSize:13,fontWeight:tab===t.id?600:400}}>
            {t.icon} {t.label}
          </button>
        ))}
      </div>

      {tab==="overview" && (
        <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(255px,1fr))",gap:12}}>
          {sections.slice(0,6).map(sec=>{ const sf=mod.fields.filter(f=>f.section===sec&&record[f.key]); if(!sf.length) return null;
            return (
              <div key={sec} style={{...S.card,marginBottom:0}}>
                <div style={{fontSize:10,fontWeight:700,color:mod.color,textTransform:"uppercase",letterSpacing:1,marginBottom:10}}>{sec}</div>
                {sf.slice(0,4).map(f=>(
                  <div key={f.key} style={{marginBottom:7}}>
                    <div style={{fontSize:11,color:C.textFaint,marginBottom:1}}>{f.label}</div>
                    <div style={{fontSize:13,color:"#e8eaed",fontWeight:500,wordBreak:"break-word"}}>{displayValue(f, record[f.key])}</div>
                  </div>
                ))}
                {sf.length>4&&<div style={{fontSize:11,color:C.textFaint}}>+{sf.length-4} more…</div>}
              </div>
            );
          })}
        </div>
      )}

      {tab==="details" && (
        <div style={S.card}>
          <div style={{display:"flex",justifyContent:"space-between",marginBottom:14}}>
            <div style={{fontSize:14,fontWeight:700,color:"#fff"}}>Full Client Record</div>
            <button style={S.btnPrimary(mod.color)} onClick={()=>setEditing(true)}>✏ Edit</button>
          </div>
          {sections.map(sec=>{ const sf=mod.fields.filter(f=>f.section===sec&&record[f.key]); if(!sf.length) return null;
            return (
              <div key={sec} style={{marginBottom:14}}>
                <div style={S.secHead}>{sec}</div>
                <div style={S.formGrid}>
                  {sf.map(f=>(
                    <div key={f.key}>
                      <div style={S.lbl}>{f.label}</div>
                      <div style={{color:C.text,fontSize:13,padding:"4px 0",borderBottom:`1px solid ${C.borderFaint}`,wordBreak:"break-word"}}>{record[f.key]}</div>
                    </div>
                  ))}
                </div>
              </div>
            );
          })}
        </div>
      )}

      {tab==="documents" && <DocumentManager clientId={record._id} moduleId={mod.id} modColor={mod.color} clientName={clientName} />}
    </div>
  );
}

// ─── Advanced Search & Filter Bar ─────────────────────────────────────────────
function SearchFilterBar({ mod, records, onFilter }) {
  const [query, setQuery] = useState("");
  const [filters, setFilters] = useState({});
  const [showFilters, setShowFilters] = useState(false);

  const filterFields = mod.filterFields.map(key => mod.fields.find(f=>f.key===key)).filter(Boolean);

  useEffect(() => {
    const q = query.toLowerCase().trim();
    let result = records;
    if (q) {
      result = result.filter(r => {
        const name = mod.nameField(r).toLowerCase();
        const email = (r.email||r.primaryContactEmail||"").toLowerCase();
        const phone = (r.phone||r.primaryContactPhone||"").toLowerCase();
        const nat   = (r.nationality||"").toLowerCase();
        const co    = (r.countryOfResidence||"").toLowerCase();
        return name.includes(q)||email.includes(q)||phone.includes(q)||nat.includes(q)||co.includes(q)||
               Object.values(r).some(v=>String(v||"").toLowerCase().includes(q));
      });
    }
    Object.entries(filters).forEach(([key, val]) => {
      if (val) result = result.filter(r => r[key] === val);
    });
    onFilter(result);
  }, [query, filters, records]);

  const setFilter = (key, val) => setFilters(p => ({ ...p, [key]: p[key]===val ? "" : val }));
  const clearAll  = () => { setQuery(""); setFilters({}); };
  const activeCount = Object.values(filters).filter(Boolean).length;

  return (
    <div style={{marginBottom:14}}>
      <div style={{display:"flex",gap:10,flexWrap:"wrap",alignItems:"center",marginBottom:8}}>
        <div style={{position:"relative",flex:1,minWidth:200}}>
          <span style={{position:"absolute",left:11,top:"50%",transform:"translateY(-50%)",color:C.textFaint,fontSize:14,pointerEvents:"none"}}>🔍</span>
          <input
            style={{...S.searchBar,width:"100%",paddingLeft:32,boxSizing:"border-box"}}
            placeholder={`Search ${mod.label.toLowerCase()} by name, email, phone, nationality…`}
            value={query} onChange={e=>setQuery(e.target.value)}
          />
        </div>
        <button onClick={()=>setShowFilters(p=>!p)} style={{...S.btnSecondary, background:showFilters||activeCount?mod.color+"22":"transparent", borderColor:showFilters||activeCount?mod.color:C.border, color:showFilters||activeCount?mod.color:C.textMuted}}>
          ⚙ Filters {activeCount>0&&<span style={{...S.badge(mod.color),marginLeft:4}}>{activeCount}</span>}
        </button>
        {(query||activeCount>0) && <button style={S.btnSecondary} onClick={clearAll}>✕ Clear</button>}
      </div>

      {showFilters && filterFields.map(f=>(
        <div key={f.key} style={{marginBottom:8}}>
          <div style={{fontSize:11,color:C.textFaint,textTransform:"uppercase",letterSpacing:.5,marginBottom:5,fontWeight:600}}>{f.label}</div>
          <div style={{display:"flex",gap:6,flexWrap:"wrap"}}>
            {f.options.map(opt=>(
              <button key={opt} style={S.chip(filters[f.key]===opt, mod.color)} onClick={()=>setFilter(f.key, opt)}>{opt}</button>
            ))}
          </div>
        </div>
      ))}
    </div>
  );
}

// ─── Module View ──────────────────────────────────────────────────────────────
function ModuleView({ mod }) {
  const KEY = "crm_" + mod.id;
  const [records, setRecords]   = useState(() => { try { return JSON.parse(localStorage.getItem(KEY)||"[]"); } catch { return []; } });
  const [filtered, setFiltered] = useState(records);
  const [modal, setModal]       = useState(null);
  const [confirmId, setConfirmId] = useState(null);
  const [toast, setToast]       = useState(null);
  const [exporting, setExporting] = useState(false);
  const [clientView, setClientView] = useState(null);

  useEffect(() => setFiltered(records), [records]);

  const persist = recs => { setRecords(recs); localStorage.setItem(KEY, JSON.stringify(recs)); };
  const handleSave = rec => { persist(records.find(r=>r._id===rec._id) ? records.map(r=>r._id===rec._id?rec:r) : [...records,rec]); setModal(null); };
  const handleDelete = id => { persist(records.filter(r=>r._id!==id)); setConfirmId(null); };

  if (clientView) {
    const live = records.find(r=>r._id===clientView._id) || clientView;
    return <ClientDashboard mod={mod} record={live}
      onBack={()=>setClientView(null)}
      onUpdate={u=>{ persist(records.map(r=>r._id===u._id?u:r)); setClientView(u); }}
      onDelete={id=>{ persist(records.filter(r=>r._id!==id)); setClientView(null); }} />;
  }

  const colFields = mod.fields.slice(0,5);

  const handleExport = () => {
    if (exporting) return;
    setExporting(true);
    setToast({msg:"⏳ Building Excel…",err:false});
    exportXLSX(records, mod.fields, mod.id,
      (fn,count)=>{ setToast({msg:`✅ Exported ${count} record(s) as "${fn}"`,err:false}); setExporting(false); },
      err=>{ setToast({msg:"❌ Export failed",err:true}); setExporting(false); }
    );
  };

  return (
    <div style={S.content}>
      {toast && <Toast msg={toast.msg} err={toast.err} onDone={()=>setToast(null)} />}
      {modal?.type==="new"  && <RecordModal mod={mod} record={null}         onSave={handleSave} onClose={()=>setModal(null)} />}
      {modal?.type==="edit" && <RecordModal mod={mod} record={modal.record} onSave={handleSave} onClose={()=>setModal(null)} />}
      {confirmId && <ConfirmModal message="Delete this record?" onConfirm={()=>handleDelete(confirmId)} onCancel={()=>setConfirmId(null)} />}

      <div style={S.statsRow}>
        {[{n:records.length,l:"Total"},{n:filtered.length,l:"Shown"},{n:mod.fields.length,l:"Fields"},{n:[...new Set(mod.fields.map(f=>f.section))].length,l:"Sections"}].map(s=>(
          <div key={s.l} style={S.statCard(mod.color)}>
            <div style={{fontSize:26,fontWeight:700,color:"#fff"}}>{s.n}</div>
            <div style={{fontSize:11,color:C.textMuted,textTransform:"uppercase",letterSpacing:.5,marginTop:2}}>{s.l}</div>
          </div>
        ))}
      </div>

      <div style={S.card}>
        <SearchFilterBar mod={mod} records={records} onFilter={setFiltered} />

        <div style={{display:"flex",justifyContent:"flex-end",gap:8,marginBottom:14,flexWrap:"wrap"}}>
          <button style={{...S.btnExport,opacity:exporting ? 0.7 : 1}} onClick={handleExport} disabled={exporting}>
            {exporting?"⏳ Exporting…":"⬇ Export Excel"}
          </button>
          <button style={S.btnPrimary(mod.color)} onClick={()=>setModal({type:"new"})}>+ Add Record</button>
        </div>

        {filtered.length===0
          ? <div style={{textAlign:"center",padding:"48px 0",color:C.textFaint}}>
              <div style={{fontSize:42,marginBottom:12}}>{mod.icon}</div>
              <div style={{fontSize:14,color:"#6b7280"}}>{records.length===0?'No records yet.':'No records match your search or filters.'}</div>
            </div>
          : <div style={{overflowX:"auto"}}>
              <table style={S.table}>
                <thead>
                  <tr>
                    <th style={S.th}>#</th>
                    {colFields.map(f=><th key={f.key} style={S.th}>{f.label}</th>)}
                    <th style={S.th}>Docs</th>
                    <th style={S.th}>Actions</th>
                  </tr>
                </thead>
                <tbody>
                  {filtered.map((r,i)=>{
                    const dc = (()=>{try{return JSON.parse(localStorage.getItem(`crm_docs_${mod.id}_${r._id}`)||"[]").length;}catch{return 0;}})();
                    return (
                      <tr key={r._id} onMouseEnter={e=>e.currentTarget.style.background=C.bg2} onMouseLeave={e=>e.currentTarget.style.background="transparent"}>
                        <td style={S.td}>{i+1}</td>
                        {colFields.map(f=>(
                          <td key={f.key} style={{...S.td,cursor:"pointer"}} onClick={()=>setClientView(r)}>
                            {r[f.key]?(f.type==="select"?<span style={S.badge(mod.color)}>{r[f.key]}</span>:displayValue(f, r[f.key]).slice(0,32)+(displayValue(f, r[f.key]).length>32?"…":"")):<span style={{color:"#3a3f4a"}}>—</span>}
                          </td>
                        ))}
                        <td style={S.td}>{dc>0?<span style={S.badge("#3b82f6")}>📁 {dc}</span>:<span style={{color:"#3a3f4a",fontSize:12}}>—</span>}</td>
                        <td style={S.td}>
                          <div style={{display:"flex",gap:5}}>
                            <button style={{...S.btnPrimary(mod.color),padding:"3px 9px",fontSize:12}} onClick={()=>setClientView(r)}>Open</button>
                            <button style={{...S.btnSecondary,padding:"3px 9px",fontSize:12}} onClick={()=>setModal({type:"edit",record:r})}>Edit</button>
                            <button style={S.btnDanger} onClick={()=>setConfirmId(r._id)}>Del</button>
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
        }
      </div>
    </div>
  );
}

// ─── Backend API URL ──────────────────────────────────────────────────────────
const API = "http://localhost:3001"; // or your actual server URL
const getAuthToken = () => localStorage.getItem("crm_auth_token");

const authFetch = (url, options = {}) => {
  const token = getAuthToken();

  return fetch(url, {
    ...options,
    headers: {
      ...(options.headers || {}),
      Authorization: token ? `Bearer ${token}` : ""
    }
  });
};


// ─── Data Import Page ─────────────────────────────────────────────────────────
function DataImport() {
  const [excelFile, setExcelFile] = useState(null);
  const [documentFiles, setDocumentFiles] = useState([]);
  const [preview, setPreview] = useState(null);
  const [result, setResult] = useState(null);
  const [loading, setLoading] = useState(false);
  const [toast, setToast] = useState(null);

const cleanDateValue = (value) => {
  if (!value) return "";

  if (typeof value === "string") {
    // Imported Excel date becomes: 2003-02-10T18:29:50.000Z
    if (value.includes("T")) {
      const d = new Date(value);
      d.setUTCDate(d.getUTCDate() + 1);

      const y = d.getUTCFullYear();
      const m = String(d.getUTCMonth() + 1).padStart(2, "0");
      const day = String(d.getUTCDate()).padStart(2, "0");

      return `${y}-${m}-${day}`;
    }

    // Excel visible format: 11-02-2003
    const match = value.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
    if (match) {
      const [, dd, mm, yyyy] = match;
      return `${yyyy}-${mm.padStart(2, "0")}-${dd.padStart(2, "0")}`;
    }

    return value;
  }

  return value;
};

const normalizeRecordDates = (moduleId, record) => {
  const mod = MODULES.find(m => m.id === moduleId);
  if (!mod) return record;

  const fixed = { ...record };

  mod.fields.forEach(f => {
    if (f.type === "date" && fixed[f.key]) {
      fixed[f.key] = cleanDateValue(fixed[f.key]);
    }
  });

  return fixed;
};

const saveImportedToLocalCRM = imported => {
  const grouped = {};

  (imported || []).forEach(item => {
    if (!item.module || !item.record) return;

    grouped[item.module] = grouped[item.module] || [];
    grouped[item.module].push(
      normalizeRecordDates(item.module, item.record)
    );
  });

  Object.entries(grouped).forEach(([moduleId, records]) => {
    const key = "crm_" + moduleId;
    let existing = [];

    try {
      existing = JSON.parse(localStorage.getItem(key) || "[]");
    } catch {
      existing = [];
    }

    const existingIds = new Set(existing.map(r => String(r._id)));
    const merged = [...existing];

    records.forEach(record => {
      if (!existingIds.has(String(record._id))) {
        merged.push(record);
      }
    });

    localStorage.setItem(key, JSON.stringify(merged));
  });
};

  const uploadExcel = async (mode) => {
    if (!excelFile) {
      setToast({ msg:"Please choose an Excel file first.", err:true });
      return;
    }

    setLoading(true);
    setToast(null);
    setResult(null);
    if (mode === "preview") setPreview(null);

    try {
      const form = new FormData();
      form.append("file", excelFile);

      const endpoint = mode === "preview" ? "/api/import/preview" : "/api/import/excel";
      const res = await authFetch(`${API}${endpoint}`, { method:"POST", body:form });
      const data = await res.json();

      if (!res.ok) throw new Error(data.error || "Import failed");

      if (mode === "preview") {
        setPreview(data);
        setToast({ msg:"✅ Preview ready", err:false });
      } else {
        saveImportedToLocalCRM(data.imported);
        setResult(data);
        setToast({ msg:`✅ Imported ${data.importedCount || 0} record(s). Open each module to see them.`, err:false });
      }
    } catch (e) {
      setToast({ msg:`❌ ${e.message}`, err:true });
    } finally {
      setLoading(false);
    }
  };

  const uploadDocuments = async () => {
    if (!documentFiles.length) {
      setToast({ msg:"Please choose at least one document.", err:true });
      return;
    }

    setLoading(true);
    setToast(null);
    setResult(null);

    try {
      const form = new FormData();
      documentFiles.forEach(file => form.append("files", file));

      const res = await authFetch(`${API}/api/import/documents`, { method:"POST", body:form });
      const data = await res.json();

      if (!res.ok) throw new Error(data.error || "Document upload failed");

      setResult(data);
      setToast({ msg:`✅ Uploaded ${data.uploadedCount || 0} document(s).`, err:false });
    } catch (e) {
      setToast({ msg:`❌ ${e.message}`, err:true });
    } finally {
      setLoading(false);
    }
  };

  const moduleCounts = (result?.imported || []).reduce((acc, item) => {
    acc[item.module] = (acc[item.module] || 0) + 1;
    return acc;
  }, {});

  return (
    <div style={S.content}>
      {toast && <Toast msg={toast.msg} err={toast.err} onDone={()=>setToast(null)} />}

      <div style={S.statsRow}>
        <div style={S.statCard("#3b82f6")}><div style={{fontSize:22,fontWeight:700,color:"#fff"}}>Excel</div><div style={{fontSize:11,color:C.textMuted,textTransform:"uppercase",letterSpacing:.5}}>Bulk CRM Import</div></div>
        <div style={S.statCard("#10b981")}><div style={{fontSize:22,fontWeight:700,color:"#fff"}}>Files</div><div style={{fontSize:11,color:C.textMuted,textTransform:"uppercase",letterSpacing:.5}}>Auto Document Sorting</div></div>
        <div style={S.statCard("#8b5cf6")}><div style={{fontSize:22,fontWeight:700,color:"#fff"}}>Postgres</div><div style={{fontSize:11,color:C.textMuted,textTransform:"uppercase",letterSpacing:.5}}>Saved to Database</div></div>
      </div>

      <div style={S.card}>
        <h2 style={{margin:"0 0 6px",color:"#fff",fontSize:18}}>Import Excel Data</h2>
        <p style={{margin:"0 0 16px",color:C.textMuted,fontSize:13}}>Upload collected client data. The backend detects the correct module by sheet name and keywords, then stores records in PostgreSQL and updates this CRM view.</p>
        <input style={S.inp} type="file" accept=".xlsx,.xls,.csv" onChange={e=>{ setExcelFile(e.target.files?.[0] || null); setPreview(null); setResult(null); }} />
        {excelFile && <div style={{fontSize:12,color:C.textMuted,marginTop:8}}>Selected: <b style={{color:C.text}}>{excelFile.name}</b></div>}
        <div style={{display:"flex",gap:8,marginTop:14,flexWrap:"wrap"}}>
          <button style={S.btnSecondary} disabled={loading || !excelFile} onClick={()=>uploadExcel("preview")}>Preview Sorting</button>
          <button style={S.btnPrimary("#3b82f6")} disabled={loading || !excelFile} onClick={()=>uploadExcel("import")}>{loading ? "Processing…" : "Import to CRM"}</button>
        </div>
      </div>

      {preview && <div style={S.card}>
        <h2 style={{margin:"0 0 12px",color:"#fff",fontSize:18}}>Preview</h2>
        <div style={{overflowX:"auto"}}>
          <table style={S.table}>
            <thead><tr><th style={S.th}>Sheet</th><th style={S.th}>Detected Module</th><th style={S.th}>Rows</th></tr></thead>
            <tbody>{preview.preview.map(p=><tr key={p.sheetName}><td style={S.td}>{p.sheetName}</td><td style={S.td}><span style={S.badge("#3b82f6")}>{p.detectedModule}</span></td><td style={S.td}>{p.totalRows}</td></tr>)}</tbody>
          </table>
        </div>
      </div>}

      {result && <div style={S.card}>
        <h2 style={{margin:"0 0 12px",color:"#fff",fontSize:18}}>Import Result</h2>
        {typeof result.importedCount === "number" && <p style={{color:C.textMuted}}>Imported <b style={{color:C.text}}>{result.importedCount}</b> record(s). Skipped <b style={{color:C.text}}>{result.skippedCount || 0}</b>.</p>}
        {Object.keys(moduleCounts).length > 0 && <div style={{display:"flex",gap:8,flexWrap:"wrap",marginBottom:12}}>{Object.entries(moduleCounts).map(([m,c])=><span key={m} style={S.badge("#8b5cf6")}>{m}: {c}</span>)}</div>}
        {typeof result.uploadedCount === "number" && <p style={{color:C.textMuted}}>Uploaded <b style={{color:C.text}}>{result.uploadedCount}</b> document(s).</p>}
        {Array.isArray(result.uploaded) && result.uploaded.length > 0 && <div style={{overflowX:"auto"}}><table style={S.table}><thead><tr><th style={S.th}>File</th><th style={S.th}>Module</th></tr></thead><tbody>{result.uploaded.map((u,i)=><tr key={u.documentId || i}><td style={S.td}>{u.filename}</td><td style={S.td}>{u.module}</td></tr>)}</tbody></table></div>}
      </div>}
    </div>
  );
}

// ─── Email Inbox ──────────────────────────────────────────────────────────────
function EmailInbox() {
  const [emails,      setEmails]      = useState(SAMPLE_EMAILS);
  const [selected,    setSelected]    = useState(null);
  const [reply,       setReply]       = useState("");
  const [generating,  setGenerating]  = useState(false);
  const [sending,     setSending]     = useState(false);
  const [toast,       setToast]       = useState(null);
  const [composeNew,  setComposeNew]  = useState(false);

  // Compose form state for sending professional client emails
  const [newEmail, setNewEmail] = useState({
    from: "",
    email: "",
    subject: "",
    body: "",
    outline: ""
  });

  const [filterCat,   setFilterCat]   = useState("All");
  const [search,      setSearch]      = useState("");
  const [aiError,     setAiError]     = useState("");
  const [gmailStatus, setGmailStatus] = useState({ connected:false, email:"", checking:true });
  const [polling,     setPolling]     = useState(false);
  const [backendOk,   setBackendOk]   = useState(false);

  useEffect(() => { checkBackend(); }, []);

  const checkBackend = async () => {
    try {
      const res = await fetch(`${API}/api/status`, { signal: AbortSignal.timeout(3000) });
      if (res.ok) {
        setBackendOk(true);
        await checkGmailStatus();
        await fetchEmails();
      }
    } catch {
      setBackendOk(false);
    } finally {
      setGmailStatus(s => ({ ...s, checking: false }));
    }
  };

  const checkGmailStatus = async () => {
    try {
      const res  = await fetch(`${API}/api/gmail/status`);
      const data = await res.json();
      setGmailStatus({ connected: data.connected, email: data.email || "", checking: false });
    } catch {
      setGmailStatus({ connected: false, email: "", checking: false });
    }
  };

  // FIX: selected email stays selected and is updated, not cleared
  const fetchEmails = async () => {
    try {
      const res = await authFetch(`${API}/api/emails`);
      const data = await res.json();
      if (Array.isArray(data) && data.length > 0) {
        setEmails(data);
        // Update selected with fresh data if it exists, keep it selected
        setSelected(prev => {
          if (!prev) return null;
          return data.find(e => String(e.id) === String(prev.id)) || prev;
        });
      }
    } catch {
      // Backend not running — keep current UI state (sample emails stay visible)
    }
  };

  const connectGmail = async () => {
    try {
      const res  = await fetch(`${API}/auth/gmail`);
      const data = await res.json();
      const popup = window.open(data.url, "gmail-auth", "width=500,height=650,left=200,top=100");
      const timer = setInterval(async () => {
        if (popup?.closed) {
          clearInterval(timer);
          await checkGmailStatus();
          await fetchEmails();
        }
      }, 1000);
    } catch {
      setToast({ msg:"❌ Could not reach backend server. Is it running?", err:true });
    }
  };

  const disconnectGmail = async () => {
    await fetch(`${API}/auth/gmail/disconnect`, { method:"POST" });
    setGmailStatus({ connected:false, email:"", checking:false });
    setToast({ msg:"Gmail disconnected", err:false });
  };

  // FIX: update selected after poll refresh
  const pollNow = async () => {
    setPolling(true);
    try {
      const res  = await fetch(`${API}/api/gmail/poll`, { method:"POST" });
      const data = await res.json();
      if (data.error) throw new Error(data.error);
      if (Array.isArray(data.emails) && data.emails.length > 0) {
        setEmails(data.emails);
        setSelected(prev => {
          if (!prev) return null;
          return data.emails.find(e => String(e.id) === String(prev.id)) || prev;
        });
      }
      setToast({ msg:"✅ Inbox refreshed", err:false });
    } catch (e) {
      setToast({ msg:`❌ Refresh failed: ${e.message}`, err:true });
    }
    setPolling(false);
  };

  const markRead = async email => {
    setSelected(email); setReply(""); setAiError("");
    if (!email.read) {
      setEmails(prev => prev.map(e => e.id===email.id ? {...e, read:true} : e));
      if (backendOk) authFetch(`${API}/api/emails/${email.id}/read`, { method:"PATCH" }).catch(()=>{});
    }
  };

  const deleteEmail = async id => {
    setEmails(prev => prev.filter(e => e.id!==id));
    if (selected?.id===id) setSelected(null);
    if (backendOk) authFetch(`${API}/api/emails/${id}`, { method:"DELETE" }).catch(()=>{});
  };

  const generateAIReply = async () => {
    if (!selected) return;
    setGenerating(true);
    setReply("");
    setAiError("");
    try {
      if (!backendOk) throw new Error("Backend not running");
      const res = await authFetch(`${API}/api/emails/${selected.id}/generate-reply`,{ method:"POST" });;
      const data = await res.json();
      if (!res.ok || data.error) throw new Error(data.error || "AI generation failed");
      setReply(data.reply || "");
    } catch (e) {
      setAiError(`AI generation failed: ${e.message}`);
    }
    setGenerating(false);
  };

  const sendReply = async () => {
    if (!reply.trim()) return;
    setSending(true);
    try {
      if (backendOk) {
        const res  = await authFetch(`${API}/api/emails/${selected.id}/send-reply`, {
          method: "POST",
          headers: { "Content-Type":"application/json" },
          body: JSON.stringify({ replyBody: reply }),
        });
        const data = await res.json();
        if (data.error) throw new Error(data.error);
        setToast({ msg: data.sent ? `✅ Reply sent to ${selected.email} via Gmail` : `✅ Reply saved (Gmail not connected)`, err:false });
      } else {
        setToast({ msg:`✅ Reply saved (backend offline)`, err:false });
      }
      setEmails(prev => prev.map(e => e.id===selected.id ? {...e, replied:true, read:true} : e));
      setReply("");
    } catch(e) {
      setToast({ msg:`❌ Send failed: ${e.message}`, err:true });
    }
    setSending(false);
  };


  const generateProfessionalEmail = async () => {
    if (!newEmail.subject.trim() || !newEmail.outline.trim()) {
      setToast({ msg: "❌ Subject and outline are required for AI generation", err: true });
      return;
    }

    setGenerating(true);

    try {
      if (!backendOk) throw new Error("Backend server is not running");

      const res = await authFetch(`${API}/api/emails/generate-professional`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          toName: newEmail.from,
          subject: newEmail.subject,
          outline: newEmail.outline
        })
      });

      const data = await res.json();
      if (!res.ok || data.error) throw new Error(data.error || "AI generation failed");

      setNewEmail(p => ({ ...p, body: data.body || "" }));
      setToast({ msg: "✅ Professional email generated", err: false });
    } catch (e) {
      setToast({ msg: `❌ AI generation failed: ${e.message}`, err: true });
    }

    setGenerating(false);
  };

  // Sends a new outbound Gmail email using the compose form.
  const addNewEmail = async () => {
    const { from, email, subject, body } = newEmail;

    if (!email.trim() || !subject.trim()) {
      setToast({ msg: "❌ Recipient email and subject are required", err: true });
      return;
    }

    setSending(true);

    try {
      if (!backendOk) throw new Error("Backend server is not running");

      const res = await authFetch(`${API}/api/emails/send-new`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          toName: from,
          toEmail: email,
          subject,
          body,
          useAI: !body.trim()
        })
      });

      const data = await res.json();
      if (!res.ok || data.error) throw new Error(data.error || "Send failed");

      setEmails(prev => [data.email, ...prev]);
      setComposeNew(false);
      setNewEmail({ from: "", email: "", subject: "", body: "", outline: "" });

      setToast({ msg: `✅ Email sent directly to ${email}`, err: false });
    } catch (e) {
      setToast({ msg: `❌ Send failed: ${e.message}`, err: true });
    }

    setSending(false);
  };

  const cats    = ["All","Urgent","Enquiry","Employer","Family"];
  const shown   = emails.filter(e => {
    const catOk  = filterCat==="All" || e.category===filterCat;
    const q      = search.toLowerCase();
    const srchOk = !q || (e.from.toLowerCase().includes(q) || e.subject.toLowerCase().includes(q) || (e.email||"").toLowerCase().includes(q));
    return catOk && srchOk;
  });
  const unread  = emails.filter(e=>!e.read).length;
  const catColor = c => ({Urgent:C.red,Enquiry:C.blue,Employer:C.amber,Family:C.green}[c]||C.textMuted);

  return (
    <div style={S.content}>
      {toast && <Toast msg={toast.msg} err={toast.err} onDone={()=>setToast(null)} />}

      {/* Gmail connection banner */}
      <div style={{...S.card, marginBottom:14, padding:"12px 16px", borderTop:`3px solid ${gmailStatus.connected ? C.green : C.amber}`}}>
        <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",flexWrap:"wrap",gap:10}}>
          <div style={{display:"flex",alignItems:"center",gap:12}}>
            <span style={{fontSize:22}}>📧</span>
            <div>
              {gmailStatus.checking
                ? <div style={{color:C.textMuted,fontSize:13}}>Checking backend…</div>
                : !backendOk
                  ? <><div style={{color:C.amber,fontWeight:700,fontSize:13}}>⚠ Backend server not running</div>
                      <div style={{color:C.textFaint,fontSize:11}}>Run <code style={{background:C.bg2,padding:"1px 5px",borderRadius:4}}>node server.js</code> in your project folder to enable Gmail & AI features</div></>
                  : gmailStatus.connected
                    ? <><div style={{color:C.green,fontWeight:700,fontSize:13}}>✅ Gmail Connected</div>
                        <div style={{color:C.textFaint,fontSize:11}}>{gmailStatus.email} · Polling every 60s</div></>
                    : <><div style={{color:C.amber,fontWeight:700,fontSize:13}}>Gmail not connected</div>
                        <div style={{color:C.textFaint,fontSize:11}}>Connect your Gmail account to receive and send real emails</div></>
              }
            </div>
          </div>
          <div style={{display:"flex",gap:8,flexWrap:"wrap"}}>
            {backendOk && !gmailStatus.connected && !gmailStatus.checking &&
              <button style={S.btnPrimary(C.green)} onClick={connectGmail}>🔗 Connect Gmail</button>}
            {backendOk && gmailStatus.connected &&
              <button style={{...S.btnPrimary(C.blue),fontSize:12}} onClick={pollNow} disabled={polling}>
                {polling?"⏳ Refreshing…":"🔄 Refresh Now"}
              </button>}
            {backendOk && gmailStatus.connected &&
              <button style={{...S.btnDanger,padding:"7px 12px",fontSize:12}} onClick={disconnectGmail}>Disconnect</button>}
          </div>
        </div>
      </div>

      {/* Compose professional email to client */}
      {composeNew && (
        <div style={S.overlay} onClick={e=>{if(e.target===e.currentTarget)setComposeNew(false);}}>
          <div style={{...S.modalBox,maxWidth:640,marginTop:70}}>
            <h3 style={{color:"#fff",margin:"0 0 6px",fontSize:16}}>✨ Compose Professional Client Email</h3>
            <p style={{color:C.textMuted,fontSize:12,margin:"0 0 16px",lineHeight:1.5}}>
              Add the recipient, subject and a short outline. Click AI generate to draft a polished professional email, then edit and send it.
            </p>

            <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:10,marginBottom:10}}>
              <div>
                <label style={S.lbl}>Recipient Name</label>
                <input
                  style={S.inp}
                  value={newEmail.from}
                  onChange={e=>setNewEmail(p=>({...p,from:e.target.value}))}
                  placeholder="e.g. Ahmed Al-Rashidi"
                />
              </div>
              <div>
                <label style={S.lbl}>Recipient Email Address <span style={{color:C.red}}>*</span></label>
                <input
                  style={S.inp}
                  type="email"
                  value={newEmail.email}
                  onChange={e=>setNewEmail(p=>({...p,email:e.target.value}))}
                  placeholder="e.g. ahmed@example.com"
                />
              </div>
            </div>

            <div style={{marginBottom:10}}>
              <label style={S.lbl}>Subject <span style={{color:C.red}}>*</span></label>
              <input
                style={S.inp}
                value={newEmail.subject}
                onChange={e=>setNewEmail(p=>({...p,subject:e.target.value}))}
                placeholder="e.g. Documents required for your visa consultation"
              />
            </div>

            <div style={{marginBottom:12}}>
  <label style={S.lbl}>AI Email Outline</label>
  <textarea
    style={{...S.ta,minHeight:90}}
    value={newEmail.outline || ""}
    onChange={e=>setNewEmail(p=>({...p,outline:e.target.value}))}
    placeholder="Write outline here: thank client, explain service, request documents, ask to book consultation..."
  />

  <button
    style={{...S.btnPrimary("#8b5cf6"), marginTop:8}}
    onClick={generateProfessionalEmail}
    disabled={generating || !backendOk}
  >
    {generating ? "Generating..." : "✨ Generate Professional Email"}
  </button>
</div>

<div style={{marginBottom:16}}>
  <label style={S.lbl}>Email Body</label>
  <textarea
    style={{...S.ta,minHeight:120}}
    value={newEmail.body}
    onChange={e=>setNewEmail(p=>({...p,body:e.target.value}))}
  />
</div>

            <div style={{display:"flex",gap:8,justifyContent:"flex-end",flexWrap:"wrap"}}>
              <button style={S.btnSecondary} onClick={()=>setComposeNew(false)}>Cancel</button>
              <button
                style={{...S.btnPrimary("#3b82f6"),opacity:(sending || !newEmail.email || !newEmail.subject) ? 0.6 : 1}}
                onClick={addNewEmail}
                disabled={sending || !newEmail.email || !newEmail.subject}
              >
                {sending ? "Sending..." : "Send Email"}
              </button>
            </div>
          </div>
        </div>
      )}

      <div style={{display:"flex",height:"calc(100vh - 190px)",gap:14}}>
        {/* Inbox pane */}
        <div style={{width:340,flexShrink:0,display:"flex",flexDirection:"column"}}>
          <div style={{...S.card,marginBottom:10,padding:"12px 14px"}}>
            <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:10}}>
              <div>
                <span style={{color:"#fff",fontWeight:700,fontSize:14}}>📧 Inbox</span>
                {unread>0&&<span style={{...S.badge(C.red),marginLeft:8}}>{unread} new</span>}
                {!backendOk&&<span style={{...S.badge(C.amber),marginLeft:6,fontSize:10}}>Demo</span>}
              </div>
              <button style={{...S.btnPrimary("#3b82f6"),padding:"4px 10px",fontSize:12}} onClick={()=>setComposeNew(true)}>+ Add</button>
            </div>
            <input style={{...S.searchBar,width:"100%",boxSizing:"border-box",marginBottom:8}} placeholder="Search emails…" value={search} onChange={e=>setSearch(e.target.value)} />
            <div style={{display:"flex",gap:5,flexWrap:"wrap"}}>
              {cats.map(c=>(<button key={c} style={S.chip(filterCat===c,"#3b82f6")} onClick={()=>setFilterCat(c)}>{c}</button>))}
            </div>
          </div>

          <div style={{flex:1,overflowY:"auto",display:"flex",flexDirection:"column",gap:5}}>
            {shown.length===0
              ? <div style={{textAlign:"center",padding:"36px 0",color:C.textFaint,fontSize:13}}>No emails found.</div>
              : shown.map(e=>(
                <div key={e.id} onClick={()=>markRead(e)}
                  style={{background:selected?.id===e.id?C.bg3:C.bg1,border:`1px solid ${selected?.id===e.id?"#3b82f6":C.border}`,borderRadius:10,padding:"10px 12px",cursor:"pointer",borderLeft:`3px solid ${selected?.id===e.id?"#3b82f6":e.read?"transparent":catColor(e.category)}`}}>
                  <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:3}}>
                    <div style={{color:e.read?C.textMuted:"#fff",fontWeight:e.read?400:700,fontSize:12,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap",flex:1}}>{e.from}</div>
                    <div style={{display:"flex",gap:4,flexShrink:0,marginLeft:7}}>
                      {!e.read&&<span style={{width:6,height:6,borderRadius:"50%",background:catColor(e.category),display:"inline-block",marginTop:3}}/>}
                      {e.replied&&<span style={S.badge(C.green)}>✓</span>}
                      {e.source==="gmail"&&<span style={{...S.badge("#3b82f6"),fontSize:9}}>Gmail</span>}
                    </div>
                  </div>
                  <div style={{color:e.read?C.textFaint:"#c8cdd6",fontSize:11,overflow:"hidden",textOverflow:"ellipsis",whiteSpace:"nowrap",marginBottom:3}}>{e.subject}</div>
                  <div style={{display:"flex",alignItems:"center",justifyContent:"space-between"}}>
                    <span style={{...S.badge(catColor(e.category)),fontSize:9}}>{e.category}</span>
                    <span style={{color:C.textFaint,fontSize:10}}>{new Date(e.received).toLocaleDateString("en-GB",{day:"2-digit",month:"short"})}</span>
                  </div>
                </div>
              ))
            }
          </div>
        </div>

        {/* Reading & reply pane */}
        <div style={{flex:1,display:"flex",flexDirection:"column",gap:10,minWidth:0}}>
          {!selected
            ? <div style={{...S.card,flex:1,display:"flex",alignItems:"center",justifyContent:"center",flexDirection:"column",gap:12}}>
                <div style={{fontSize:44}}>📧</div>
                <div style={{color:C.textMuted,fontSize:13}}>Select an email to read and reply</div>
                {!backendOk&&<div style={{color:C.textFaint,fontSize:12,textAlign:"center",maxWidth:340,lineHeight:1.6}}>
                  Start the backend server to enable real Gmail sync and AI replies.<br/>
                  <code style={{background:C.bg2,padding:"2px 6px",borderRadius:4,fontSize:11}}>node server.js</code>
                </div>}
              </div>
            : <>
                <div style={{...S.card,marginBottom:0}}>
                  <div style={{display:"flex",alignItems:"flex-start",justifyContent:"space-between",flexWrap:"wrap",gap:10}}>
                    <div style={{flex:1}}>
                      <div style={{fontSize:15,fontWeight:700,color:"#fff",marginBottom:5}}>{selected.subject}</div>
                      <div style={{color:C.textMuted,fontSize:12}}>
                        <strong style={{color:"#fff"}}>{selected.from}</strong>
                        {selected.email && <> &lt;{selected.email}&gt;</>}
                      </div>
                      <div style={{color:C.textFaint,fontSize:11,marginTop:2}}>
                        {new Date(selected.received).toLocaleString("en-GB",{dateStyle:"medium",timeStyle:"short"})}
                        {" · "}<span style={S.badge(catColor(selected.category))}>{selected.category}</span>
                        {selected.source==="gmail"&&<> · <span style={S.badge("#3b82f6")}>From Gmail</span></>}
                        {/* Warn if no reply address */}
                        {!selected.email&&<> · <span style={{color:C.amber,fontWeight:600}}>⚠ No reply address</span></>}
                      </div>
                    </div>
                    <button style={S.btnDanger} onClick={()=>deleteEmail(selected.id)}>🗑 Delete</button>
                  </div>
                </div>

                <div style={{...S.card,flex:1,overflowY:"auto",marginBottom:0}}>
                  <pre style={{margin:0,color:C.text,fontSize:13,lineHeight:1.7,whiteSpace:"pre-wrap",fontFamily:"inherit"}}>{selected.body}</pre>
                </div>

                <div style={{...S.card,marginBottom:0}}>
                  <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:10,flexWrap:"wrap",gap:8}}>
                    <div style={{fontSize:13,fontWeight:700,color:"#fff"}}>✍ Reply to {selected.from.split(" ")[0]}</div>
                    <button onClick={generateAIReply} disabled={generating||!backendOk}
                      style={{...S.btnPrimary("#8b5cf6"),opacity:(generating || !backendOk) ? 0.6 : 1,fontSize:12,padding:"6px 13px"}}
                      title={!backendOk?"Start the backend server to use AI replies":""}>
                      {generating?"⏳ Generating…":"✨ AI Auto-Reply"}
                    </button>
                  </div>
                  {aiError&&<div style={{color:"#fca5a5",fontSize:12,marginBottom:8,padding:"8px 10px",background:"#2e1a1a",borderRadius:6}}>{aiError}</div>}
                  {generating&&<div style={{padding:"14px",textAlign:"center",color:C.textMuted,fontSize:13,marginBottom:8,background:C.bg2,borderRadius:8}}>
                    <div style={{fontSize:18,marginBottom:4}}>✨</div>Generating professional reply via Azure OpenAI…
                  </div>}
                  <textarea style={{...S.ta,minHeight:150,marginBottom:10}} placeholder={backendOk?"Type reply or click AI Auto-Reply…":"Type reply manually (start backend for AI replies)…"} value={reply} onChange={e=>setReply(e.target.value)} />
                  <div style={{display:"flex",gap:8,justifyContent:"space-between",alignItems:"center"}}>
                    <div style={{fontSize:11,color:C.textFaint}}>
                      {!selected.email
                        ? <span style={{color:C.amber}}>⚠ Add a sender email address to enable sending</span>
                        : gmailStatus.connected ? `✅ Will send to ${selected.email} via Gmail`
                        : backendOk ? "⚠ Gmail not connected — reply saved only"
                        : "ℹ Backend offline — reply saved locally"}
                    </div>
                    <div style={{display:"flex",gap:8}}>
                      <button style={S.btnSecondary} onClick={()=>setReply("")}>Clear</button>
                      <button onClick={sendReply} disabled={!reply.trim()||sending||!selected.email}
                        style={{...S.btnPrimary("#3b82f6"),opacity:(!reply.trim() || sending || !selected.email) ? 0.5 : 1}}
                        title={!selected.email?"No sender email address — cannot send reply":""}>
                        {sending?"⏳ Sending…":gmailStatus.connected?"📤 Send via Gmail":"📤 Send Reply"}
                      </button>
                    </div>
                  </div>
                </div>
              </>
          }
        </div>
      </div>
    </div>
  );
}

// ─── Dashboard ────────────────────────────────────────────────────────────────
function Dashboard({ onNav }) {
  const counts = {};
  MODULES.forEach(m=>{ try{counts[m.id]=JSON.parse(localStorage.getItem("crm_"+m.id)||"[]").length;}catch{counts[m.id]=0;} });
  const total = Object.values(counts).reduce((a,b)=>a+b,0);
  const emails = (() => { try { const s=localStorage.getItem("crm_emails"); return s?JSON.parse(s):SAMPLE_EMAILS; } catch { return SAMPLE_EMAILS; } })();
  const unread = emails.filter(e=>!e.read).length;

  return (
    <div style={S.content}>
      <div style={{marginBottom:22}}>
        <div style={{fontSize:11,color:C.textFaint,textTransform:"uppercase",letterSpacing:1.5,marginBottom:5,fontWeight:600}}>GUIDANCEPLUSNI</div>
        <h2 style={{margin:"0 0 5px",color:"#fff",fontSize:22,fontWeight:700}}>CRM Dashboard</h2>
        <p style={{margin:0,color:C.textMuted,fontSize:13}}>Immigration, student, lead & employer management — all in one place.</p>
      </div>

      <div style={S.statsRow}>
        <div style={S.statCard("#3b82f6")}>
          <div style={{fontSize:30,fontWeight:700,color:"#fff"}}>{total}</div>
          <div style={{fontSize:11,color:C.textMuted,textTransform:"uppercase",letterSpacing:.5,marginTop:2}}>Total Records</div>
        </div>
        {MODULES.map(m=>(
          <div key={m.id} style={S.statCard(m.color)}>
            <div style={{fontSize:30,fontWeight:700,color:"#fff"}}>{counts[m.id]}</div>
            <div style={{fontSize:11,color:C.textMuted,textTransform:"uppercase",letterSpacing:.5,marginTop:2}}>{m.label}</div>
          </div>
        ))}
        <div style={S.statCard(C.purple)}>
          <div style={{fontSize:30,fontWeight:700,color:"#fff"}}>{unread}</div>
          <div style={{fontSize:11,color:C.textMuted,textTransform:"uppercase",letterSpacing:.5,marginTop:2}}>Unread Emails</div>
        </div>
      </div>

      <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(270px,1fr))",gap:14,marginBottom:14}}>
        {MODULES.map(m=>(
          <div key={m.id} style={{...S.card,borderTop:`3px solid ${m.color}`,cursor:"pointer"}} onClick={()=>onNav(m.id)}
            onMouseEnter={e=>e.currentTarget.style.background=C.bg2} onMouseLeave={e=>e.currentTarget.style.background=C.bg1}>
            <div style={{display:"flex",alignItems:"center",gap:11,marginBottom:10}}>
              <span style={{fontSize:24}}>{m.icon}</span>
              <div>
                <div style={{fontWeight:700,color:"#fff",fontSize:14}}>{m.label}</div>
                <div style={{color:C.textMuted,fontSize:12}}>{m.fields.length} fields · {[...new Set(m.fields.map(f=>f.section))].length} sections</div>
              </div>
            </div>
            <div style={{color:C.textMuted,fontSize:13}}><span style={{color:"#fff",fontWeight:700,fontSize:20}}>{counts[m.id]}</span> records</div>
            <div style={{marginTop:8,fontSize:12,color:m.color,fontWeight:600}}>Open module →</div>
          </div>
        ))}

        <div style={{...S.card,borderTop:`3px solid ${C.purple}`,cursor:"pointer"}} onClick={()=>onNav("email")}
          onMouseEnter={e=>e.currentTarget.style.background=C.bg2} onMouseLeave={e=>e.currentTarget.style.background=C.bg1}>
          <div style={{display:"flex",alignItems:"center",gap:11,marginBottom:10}}>
            <span style={{fontSize:24}}>📧</span>
            <div>
              <div style={{fontWeight:700,color:"#fff",fontSize:14}}>Email Inbox</div>
              <div style={{color:C.textMuted,fontSize:12}}>AI-powered auto-reply</div>
            </div>
          </div>
          <div style={{color:C.textMuted,fontSize:13}}><span style={{color:"#fff",fontWeight:700,fontSize:20}}>{unread}</span> unread · {emails.length} total</div>
          <div style={{marginTop:8,fontSize:12,color:C.purple,fontWeight:600}}>Open inbox →</div>
        </div>
      </div>

      <div style={{...S.card,borderTop:`3px solid #3b82f6`}}>
        <div style={{fontSize:13,fontWeight:700,color:"#fff",marginBottom:10}}>✨ Features</div>
        <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(200px,1fr))",gap:10}}>
          {[
            {icon:"🔍",t:"Smart Search & Filters",d:"Search by name, email, phone. Filter by status, priority, nationality"},
            {icon:"👤",t:"Client Profiles",d:"Individual dashboards per client with overview, full details & documents"},
            {icon:"📁",t:"Document Upload",d:"Upload & download passports, visas, bank statements — organised by category"},
            {icon:"📧",t:"AI Email Assistant",d:"Generate replies and professional client emails from outlines"},
            {icon:"✏",t:"Full Admin Controls",d:"Add, edit and delete records & documents across all modules"},
            {icon:"⬇",t:"Excel Export",d:"Export any module to .xlsx instantly"},
          ].map(f=>(
            <div key={f.t} style={{background:C.bg2,borderRadius:8,padding:"11px 13px",border:`1px solid ${C.border}`}}>
              <div style={{fontSize:18,marginBottom:5}}>{f.icon}</div>
              <div style={{color:"#fff",fontSize:13,fontWeight:600,marginBottom:3}}>{f.t}</div>
              <div style={{color:C.textMuted,fontSize:12}}>{f.d}</div>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}

function LoginPage({ onLogin }) {
  const [mode, setMode] = useState("login");
  const [form, setForm] = useState({ name: "", email: "", password: "" });
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");

  const submit = async e => {
    e.preventDefault();
    setError("");
    setLoading(true);

    try {
      const endpoint = mode === "login" ? "/api/auth/login" : "/api/auth/register";

      const res = await fetch(`${API}${endpoint}`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(form)
      });

      const data = await res.json();

      if (!res.ok || data.error) {
        throw new Error(data.error || "Authentication failed");
      }

      localStorage.setItem("crm_auth_token", data.token);
      localStorage.setItem("crm_auth_user", JSON.stringify(data.user));
      onLogin(data.user);
    } catch (err) {
      setError(err.message);
    }

    setLoading(false);
  };

  return (
    <div style={{
      minHeight: "100vh",
      background: C.bg0,
      display: "flex",
      alignItems: "center",
      justifyContent: "center",
      color: C.text,
      fontFamily: "'Segoe UI',system-ui,sans-serif"
    }}>
      <form onSubmit={submit} style={{
        width: 380,
        background: C.bg1,
        border: `1px solid ${C.border}`,
        borderRadius: 16,
        padding: 26
      }}>
        <h2 style={{margin:"0 0 6px",color:"#fff"}}>
          {mode === "login" ? "GuidancePlusNI Login" : "Create Account"}
        </h2>

        <p style={{margin:"0 0 20px",color:C.textMuted,fontSize:13}}>
          {mode === "login"
            ? "Enter your email and password to access the CRM."
            : "Create your account to access the CRM."}
        </p>

        {error && (
          <div style={{
            background:"#2e1a1a",
            color:"#fca5a5",
            border:"1px solid #ef444444",
            padding:"9px 11px",
            borderRadius:8,
            marginBottom:12,
            fontSize:13
          }}>
            {error}
          </div>
        )}

        {mode === "register" && (
          <div style={{marginBottom:12}}>
            <label style={S.lbl}>Name</label>
            <input
              style={S.inp}
              type="text"
              value={form.name}
              onChange={e=>setForm(p=>({...p,name:e.target.value}))}
              required
            />
          </div>
        )}

        <div style={{marginBottom:12}}>
          <label style={S.lbl}>Email Address</label>
          <input
            style={S.inp}
            type="email"
            value={form.email}
            onChange={e=>setForm(p=>({...p,email:e.target.value}))}
            required
          />
        </div>

        <div style={{marginBottom:18}}>
          <label style={S.lbl}>Password</label>
          <input
            style={S.inp}
            type="password"
            value={form.password}
            onChange={e=>setForm(p=>({...p,password:e.target.value}))}
            required
          />
        </div>

        <button
          type="submit"
          style={{...S.btnPrimary("#3b82f6"),width:"100%",justifyContent:"center",marginBottom:10}}
          disabled={loading}
        >
          {loading ? "Please wait..." : mode === "login" ? "Login" : "Create Account"}
        </button>

        <button
          type="button"
          style={{...S.btnSecondary,width:"100%",justifyContent:"center",marginBottom:10}}
          onClick={() => {
            window.location.href = `${API}/api/auth/google`;
          }}
        >
          Continue with Google
        </button>

        <button
          type="button"
          style={{...S.btnSecondary,width:"100%",justifyContent:"center"}}
          onClick={() => {
            setError("");
            setMode(mode === "login" ? "register" : "login");
          }}
        >
          {mode === "login"
            ? "Need an account? Create one"
            : "Already have an account? Login"}
        </button>
      </form>
    </div>
  );
}
// ─── Root App ─────────────────────────────────────────────────────────────────
export default function App() {
  const [user, setUser] = useState(() => {
    try {
      return JSON.parse(localStorage.getItem("crm_auth_user") || "null");
    } catch {
      return null;
    }
  });

  const [active, setActive] = useState("dashboard");
  useEffect(() => {
  const params = new URLSearchParams(window.location.search);
  const token = params.get("token");

  if (token) {
    localStorage.setItem("crm_auth_token", token);
    window.history.replaceState({}, "", "/");

    authFetch(`${API}/api/auth/me`)
      .then(res => res.json())
      .then(data => {
        if (data.user) {
          localStorage.setItem("crm_auth_user", JSON.stringify(data.user));
          setUser(data.user);
        }
      })
      .catch(() => {
        localStorage.removeItem("crm_auth_token");
      });
  }
}, []);

  const logout = () => {
    localStorage.removeItem("crm_auth_token");
    localStorage.removeItem("crm_auth_user");
    setUser(null);
  };

  if (!user) {
    return <LoginPage onLogin={setUser} />;
  }
  const mod = MODULES.find(m=>m.id===active);
  const emails = (() => { try { const s=localStorage.getItem("crm_emails"); return s?JSON.parse(s):SAMPLE_EMAILS; } catch { return SAMPLE_EMAILS; } })();
  const unread = emails.filter(e=>!e.read).length;

  const navItems = [
    {id:"dashboard",label:"Dashboard",icon:"⊞",color:"#3b82f6"},
    {id:"import",label:"Data Import",icon:"⬆",color:"#10b981"},
    ...MODULES.map(m=>({id:m.id,label:m.label,icon:m.icon,color:m.color})),
    {id:"email",label:`Email Inbox`,icon:"📧",color:C.purple,badge:unread>0?unread:null},
  ];

  return (
    <div style={S.shell}>
      <div style={S.sidebar}>
        <div style={{padding:"18px 14px 14px",borderBottom:`1px solid ${C.border}`}}>
          <div style={{fontSize:13,fontWeight:700,color:"#fff",letterSpacing:1,textTransform:"uppercase"}}>GuidancePlusNI</div>
          <div style={{fontSize:10,color:C.textFaint,marginTop:2}}>CRM System v4.1</div>
        </div>
        <div style={{padding:"10px 0",flex:1,overflowY:"auto"}}>
          <div style={{padding:"5px 14px 7px",fontSize:10,color:C.textFaint,textTransform:"uppercase",letterSpacing:1,fontWeight:600}}>Navigation</div>
          {navItems.map(n=>(
            <div key={n.id} style={S.navItem(active===n.id,n.color)} onClick={()=>setActive(n.id)}>
              <span style={{fontSize:14}}>{n.icon}</span>
              <span style={{fontSize:12,lineHeight:1.3,flex:1}}>{n.label}</span>
              {n.badge&&<span style={{...S.badge(C.red),fontSize:10,padding:"1px 6px"}}>{n.badge}</span>}
            </div>
          ))}
        </div>
        <div style={{padding:"10px 14px",borderTop:`1px solid ${C.border}`,fontSize:11,color:C.textFaint}}>© 2025 GUIDANCEPLUSNI</div>
      </div>

      <div style={S.main}>
        <div style={S.topbar}>
          <div style={{fontSize:17,fontWeight:700,color:"#fff"}}>
            {active==="dashboard"?"Dashboard":active==="import"?"Data Import":active==="email"?"Email Inbox":mod?.label}
            <button style={S.btnSecondary} onClick={logout}>Logout</button>
          </div>
          {mod&&<div style={{fontSize:12,color:C.textMuted}}>{mod.fields.length} fields · {[...new Set(mod.fields.map(f=>f.section))].length} sections</div>}
          {active==="email"&&unread>0&&<span style={S.badge(C.red)}>{unread} unread</span>}
        </div>
        {active==="dashboard" ? <Dashboard onNav={setActive} />
         : active==="import"  ? <DataImport />
         : active==="email"   ? <EmailInbox />
         : mod                ? <ModuleView key={mod.id} mod={mod} />
         : null}
      </div>
    </div>
  );
}