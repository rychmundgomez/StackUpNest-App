<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Loan Agreement Generator</title>

<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&amp;display=swap" rel="stylesheet">
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Material+Symbols+Rounded:opsz,wght,FILL,GRAD@20..48,400,0,0&amp;display=block" />

<!-- WARNING: cdn.tailwindcss.com compiles Tailwind in the browser on every page
     load and Tailwind documents it as development-only. It is pinned here to stop
     a silent major-version break, but this must be replaced with a pre-built
     stylesheet before this tool is used commercially. -->
<script src="https://cdn.tailwindcss.com/3.4.16"></script>
<script>
  tailwind.config = { darkMode: 'class', theme: { extend: {} } };
</script>

<style>
  html { font-family: 'Inter', system-ui, sans-serif; }
  * { box-sizing: border-box; }

  .material-symbols-rounded {
    font-family: 'Material Symbols Rounded';
    font-weight: normal; font-style: normal;
    display: inline-block; line-height: 1; white-space: nowrap;
    word-wrap: normal; direction: ltr;
    -webkit-font-feature-settings: 'liga';
    -webkit-font-smoothing: antialiased;
    font-variation-settings: 'FILL' 0, 'wght' 400, 'GRAD' 0, 'opsz' 24;
    vertical-align: middle;
    user-select: none;
  }

  /* Component classes (previously @apply in index.css) */
  .form-input {
    width: 100%; padding: 0.625rem 0.75rem; border-radius: 0.5rem;
    border: 1px solid #e5e7eb; background: #fff; color: #111827;
    font-size: 0.875rem; font-weight: 500;
    transition: all 150ms;
  }
  .form-input::placeholder { color: #9ca3af; }
  .form-input:focus { outline: none; box-shadow: 0 0 0 2px #3b82f6; border-color: transparent; }
  .dark .form-input { border-color: #4b5563; background: #1f2937; color: #f3f4f6; }
  .dark .form-input::placeholder { color: #6b7280; }

  .form-label {
    display: block; font-size: 0.75rem; font-weight: 600; color: #6b7280;
    text-transform: uppercase; letter-spacing: 0.05em; margin-bottom: 0.375rem;
  }
  .dark .form-label { color: #9ca3af; }

  .btn-primary {
    display: inline-flex; align-items: center; gap: 0.5rem;
    padding: 0.625rem 1.25rem; border-radius: 0.5rem;
    background: #2563eb; color: #fff; font-size: 0.875rem; font-weight: 600;
    transition: all 150ms; box-shadow: 0 1px 2px rgba(0,0,0,0.05);
    border: none; cursor: pointer;
  }
  .btn-primary:hover { background: #1d4ed8; }
  .btn-primary:disabled { opacity: 0.5; cursor: not-allowed; }

  .btn-secondary {
    display: inline-flex; align-items: center; gap: 0.5rem;
    padding: 0.5rem 1rem; border-radius: 0.5rem;
    border: 1px solid #e5e7eb; background: #fff; color: #374151;
    font-size: 0.875rem; font-weight: 500; transition: all 150ms; cursor: pointer;
  }
  .btn-secondary:hover { background: #f9fafb; }
  .btn-secondary:disabled { opacity: 0.5; cursor: not-allowed; }
  .dark .btn-secondary { border-color: #4b5563; background: #1f2937; color: #d1d5db; }
  .dark .btn-secondary:hover { background: #374151; }

  .card { background: #fff; border-radius: 0.75rem; border: 1px solid #e5e7eb; box-shadow: 0 1px 2px rgba(0,0,0,0.05); }
  .dark .card { background: #1f2937; border-color: #374151; }

  .section-header { display: flex; align-items: center; gap: 0.75rem; padding: 1rem 1.5rem; border-bottom: 1px solid #f3f4f6; }
  .dark .section-header { border-color: #374151; }

  .calc-row { display: flex; align-items: center; justify-content: space-between; padding: 0.5rem 0; font-size: 0.875rem; }

  /* Print styles */
  @media print {
    body * { visibility: hidden; }
    #print-area, #print-area * { visibility: visible; }
    #print-area { position: absolute; left: 0; top: 0; width: 100%; }
  }

  /* Blob animation (home page) */
  @keyframes blob {
    0%, 100% { transform: translate(0, 0) scale(1); }
    33% { transform: translate(30px, -50px) scale(1.1); }
    66% { transform: translate(-20px, 20px) scale(0.9); }
  }
  .animate-blob { animation: blob 7s infinite; }
  .animation-delay-2000 { animation-delay: 2s; }
  .animation-delay-4000 { animation-delay: 4s; }

  /* Toast slide-up */
  @keyframes slideUp {
    from { opacity: 0; transform: translateY(12px); }
    to   { opacity: 1; transform: translateY(0); }
  }
</style>
</head>
<body>
<div id="root"></div>

<script crossorigin="anonymous" src="https://unpkg.com/react@18.3.1/umd/react.production.min.js" referrerpolicy="no-referrer"></script>
<script crossorigin="anonymous" src="https://unpkg.com/react-dom@18.3.1/umd/react-dom.production.min.js" referrerpolicy="no-referrer"></script>
<script crossorigin="anonymous" src="https://unpkg.com/@babel/standalone@7.24.7/babel.min.js" referrerpolicy="no-referrer"></script>
<!-- Same broken URL as the dashboard had: cdnjs never published jspdf 2.5.2, so
     this returned 404 on every load and silently fell through to the fallback. -->
<script src="https://cdn.jsdelivr.net/npm/jspdf@2.5.2/dist/jspdf.umd.min.js"
  integrity="sha384-en/ztfPSRkGfME4KIm05joYXynqzUgbsG5nMrj/xEFAHXkeZfO3yMK8QQ+mP7p1/"
  crossorigin="anonymous" referrerpolicy="no-referrer"
  onerror="this.onerror=null;var s=document.createElement('script');s.src='https://unpkg.com/jspdf@2.5.2/dist/jspdf.umd.min.js';s.integrity='sha384-en/ztfPSRkGfME4KIm05joYXynqzUgbsG5nMrj/xEFAHXkeZfO3yMK8QQ+mP7p1/';s.crossOrigin='anonymous';document.head.appendChild(s);"></script>
<script src="https://cdn.jsdelivr.net/npm/docx@8.5.0/build/index.umd.min.js"
  integrity="sha384-FycsogZbaX8lWofCovAsu/4Zn+hNlGu29U1sGJnT30r7WWPzA4071wlpUKFPCw/m"
  crossorigin="anonymous" referrerpolicy="no-referrer"
  onerror="this.onerror=null;var s=document.createElement('script');s.src='https://unpkg.com/docx@8.5.0/build/index.umd.min.js';s.integrity='sha384-FycsogZbaX8lWofCovAsu/4Zn+hNlGu29U1sGJnT30r7WWPzA4071wlpUKFPCw/m';s.crossOrigin='anonymous';document.head.appendChild(s);"></script>

<script type="text/babel" data-presets="react">
const { useState, useEffect } = React;

/* ============================================================
   HELPERS  (previously src/utils/helpers.js)
   ============================================================ */

const formatGHS = (amount) => {
  if (!amount && amount !== 0) return 'GHS 0.00';
  return `GHS ${Number(amount).toLocaleString('en-GH', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  })}`;
};

const formatDate = (dateStr) => {
  if (!dateStr) return '___________';
  try {
    const d = new Date(dateStr + 'T00:00:00');
    return d.toLocaleDateString('en-GH', { day: 'numeric', month: 'long', year: 'numeric' });
  } catch {
    return dateStr;
  }
};

const calculateLoan = (loanAmount, interestRate, penaltyRate) => {
  const principal = parseFloat(loanAmount) || 0;
  const interest = parseFloat(interestRate) || 0;
  const penalty = parseFloat(penaltyRate) || 0;

  const interestAmount = principal * (interest / 100);
  const totalRepayment = principal + interestAmount;
  const penaltyAmount = totalRepayment * (penalty / 100);
  const amountAfterPenalty = totalRepayment + penaltyAmount;

  return { principal, interestAmount, totalRepayment, penaltyAmount, amountAfterPenalty };
};

// The recurring default-interest clause re-charges every N days, where N is
// the same gap between when the loan was given and its own due date -- so a
// 2-week loan re-charges every 2 weeks overdue, a 1-month loan every month.
const calculateCycleDays = (dateLoanGiven, dueDate) => {
  try {
    const d1 = new Date(dateLoanGiven + 'T00:00:00');
    const d2 = new Date(dueDate + 'T00:00:00');
    const diff = Math.round((d2 - d1) / 86400000);
    return diff > 0 ? diff : 0;
  } catch (e) {
    return 0;
  }
};

const generateAgreementNumber = (existingAgreements = []) => {
  const today = new Date();
  const dateStr = today.toISOString().slice(0, 10).replace(/-/g, '');
  const todayAgreements = existingAgreements.filter((a) => a.agreementNumber && a.agreementNumber.includes(dateStr));
  const seq = String(todayAgreements.length + 1).padStart(3, '0');
  return `LAG-${dateStr}-${seq}`;
};

const STORAGE_KEY = 'lag_agreements';

const saveAgreementToHistory = (agreementData) => {
  try {
    const existing = getAgreementHistory();
    const updated = [agreementData, ...existing].slice(0, 100);
    localStorage.setItem(STORAGE_KEY, JSON.stringify(updated));
    return true;
  } catch {
    return false;
  }
};

const getAgreementHistory = () => {
  try {
    const data = localStorage.getItem(STORAGE_KEY);
    return data ? JSON.parse(data) : [];
  } catch {
    return [];
  }
};

const deleteAgreementFromHistory = (id) => {
  try {
    const existing = getAgreementHistory();
    const updated = existing.filter((a) => a.id !== id);
    localStorage.setItem(STORAGE_KEY, JSON.stringify(updated));
    return true;
  } catch {
    return false;
  }
};

const DRAFT_KEY = 'lag_draft';

const saveDraft = (formData) => {
  try {
    localStorage.setItem(DRAFT_KEY, JSON.stringify({ ...formData, savedAt: new Date().toISOString() }));
    return true;
  } catch {
    return false;
  }
};

const loadDraft = () => {
  try {
    const data = localStorage.getItem(DRAFT_KEY);
    return data ? JSON.parse(data) : null;
  } catch {
    return null;
  }
};

const clearDraft = () => {
  try { localStorage.removeItem(DRAFT_KEY); } catch {}
};

// Dependency-free replacement for file-saver's saveAs — a Blob plus a
// temporary <a download> covers every browser this needs.
const saveBlob = (blob, filename) => {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
};

/* ============================================================
   AGREEMENT BUILDER  (previously src/utils/agreementBuilder.js)
   ============================================================ */

const buildAgreementText = (data, calculations, agreementNumber) => {
  const today = formatDate(new Date().toISOString().slice(0, 10));

  return {
    agreementNumber,
    generatedDate: today,
    lenderName: data.lenderName,
    lenderPhone: data.lenderPhone,
    lenderAddress: data.lenderAddress,
    borrowerName: data.borrowerName,
    borrowerPhone: data.borrowerPhone,
    borrowerGhanaCard: data.borrowerGhanaCard,
    borrowerAddress: data.borrowerAddress,
    borrowerOccupation: data.borrowerOccupation,
    loanAmount: formatGHS(calculations.principal),
    interestRate: `${data.interestRate}%`,
    interestAmount: formatGHS(calculations.interestAmount),
    totalRepayment: formatGHS(calculations.totalRepayment),
    penaltyRate: `${data.penaltyRate}%`,
    penaltyAmount: formatGHS(calculations.penaltyAmount),
    amountAfterPenalty: formatGHS(calculations.amountAfterPenalty),
    dateLoanGiven: formatDate(data.dateLoanGiven),
    dueDate: formatDate(data.dueDate),
    cycleDaysLabel: (() => {
      const n = calculateCycleDays(data.dateLoanGiven, data.dueDate);
      return n === 1 ? '1 day' : `${n} days`;
    })(),
    witnessName: data.witnessName,
    witnessPhone: data.witnessPhone,
    witnessAddress: data.witnessAddress,
  };
};

const getAgreementBodyText = (a) => `LOAN AGREEMENT

Agreement Number: ${a.agreementNumber}
Date: ${a.generatedDate}

This Agreement is made on ${a.generatedDate}, between:

LENDER
Name: ${a.lenderName}
Phone: ${a.lenderPhone}
Address: ${a.lenderAddress}

BORROWER
Name: ${a.borrowerName}
Phone Number: ${a.borrowerPhone}
Ghana Card Number: ${a.borrowerGhanaCard}
Address: ${a.borrowerAddress}
Occupation: ${a.borrowerOccupation}

The Lender agrees to lend the Borrower the sum of ${a.loanAmount} on ${a.dateLoanGiven}.

The Borrower agrees to repay the loan together with ${a.interestRate} interest, making a total repayment amount of ${a.totalRepayment}.

The repayment shall be made in full on or before ${a.dueDate}.

If the Borrower fails to repay the amount due by the agreed date, a ${a.penaltyRate} penalty shall be applied to the outstanding amount.

The revised total amount payable after the penalty shall be ${a.amountAfterPenalty}.

In addition to the one-time penalty above, for as long as any part of the loan remains unpaid after the due date, a further ${a.interestRate} interest shall be charged on the outstanding principal balance for every additional ${a.cycleDaysLabel} (the same interval between the date the loan was given and the due date) that it remains unpaid, calculated only on the principal amount still owed at that time and not on interest already charged.

Should the Borrower fail to settle the outstanding amount after the due date, the Borrower agrees that the Lender may take lawful legal action to recover the debt, including any associated legal and recovery costs.

Both parties confirm that they have read, understood, and agreed to the terms of this Agreement.

LENDER
Name: ${a.lenderName}
Signature: ___________________________
Date: ___________________________

BORROWER
Name: ${a.borrowerName}
Signature: ___________________________
Date: ___________________________

WITNESS
Name: ${a.witnessName}
Phone: ${a.witnessPhone}
Address: ${a.witnessAddress}
Signature: ___________________________
Date: ___________________________`;

/* ============================================================
   PDF GENERATOR  (previously src/utils/pdfGenerator.js)
   Uses the jsPDF UMD build — window.jspdf.jsPDF
   ============================================================ */

const generatePDF = (agreementData) => {
  if (!window.jspdf || !window.jspdf.jsPDF) {
    throw new Error('PDF library did not load. Try refreshing the page, or check for a browser extension (ad-blocker, privacy tool) blocking script loading.');
  }
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });

  const pageW = doc.internal.pageSize.getWidth();
  const pageH = doc.internal.pageSize.getHeight();
  const margin = 20;
  const contentW = pageW - margin * 2;
  let y = margin;

  const pageNum = { current: 1 };

  const addHeader = () => {
    doc.setFillColor(30, 58, 95);
    doc.rect(0, 0, pageW, 12, 'F');
    doc.setTextColor(255, 255, 255);
    doc.setFontSize(9);
    doc.setFont('helvetica', 'normal');
    doc.text(`LOAN AGREEMENT  |  Ref: ${agreementData.agreementNumber}`, margin, 8);
    doc.text(`Page ${pageNum.current}`, pageW - margin, 8, { align: 'right' });
    doc.setTextColor(0, 0, 0);
  };

  const addPage = () => {
    doc.addPage();
    pageNum.current++;
    y = margin;
    addHeader();
  };

  const checkPageBreak = (needed = 10) => {
    if (y + needed > pageH - margin - 10) addPage();
  };

  const line = (x1, y1, x2, y2, color = [200, 200, 200]) => {
    doc.setDrawColor(...color);
    doc.line(x1, y1, x2, y2);
    doc.setDrawColor(0, 0, 0);
  };

  const sectionTitle = (title) => {
    checkPageBreak(14);
    doc.setFillColor(243, 246, 253);
    doc.roundedRect(margin, y, contentW, 8, 1, 1, 'F');
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(10);
    doc.setTextColor(30, 58, 95);
    doc.text(title.toUpperCase(), margin + 3, y + 5.5);
    doc.setTextColor(0, 0, 0);
    y += 11;
  };

  const field = (label, value, indent = 0) => {
    checkPageBreak(8);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(10);
    doc.setTextColor(120, 120, 140);
    doc.text(label, margin + indent, y);
    doc.setFont('helvetica', 'normal');
    doc.setTextColor(30, 30, 50);
    const lines = doc.splitTextToSize(value || '\u2014', contentW - indent - 45);
    doc.text(lines, margin + indent + 45, y);
    y += lines.length * 5.5 + 1;
  };

  const bodyText = (text) => {
    doc.setFont('times', 'normal');
    doc.setFontSize(12);
    doc.setTextColor(40, 40, 60);
    const lines = doc.splitTextToSize(text, contentW);
    lines.forEach((lineText) => {
      checkPageBreak(7);
      doc.text(lineText, margin, y);
      y += 6;
    });
  };

  const signatureBlock = (role, name) => {
    checkPageBreak(30);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(11);
    doc.setTextColor(30, 58, 95);
    doc.text(role, margin, y);
    y += 5;
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(11);
    doc.setTextColor(40, 40, 60);
    doc.text(`Name: ${name}`, margin, y);
    y += 8;
    doc.text('Signature:', margin, y);
    line(margin + 22, y, margin + 90, y, [80, 80, 80]);
    y += 7;
    doc.text('Date:', margin, y);
    line(margin + 14, y, margin + 70, y, [80, 80, 80]);
    y += 10;
  };

  const a = agreementData;

  addHeader();
  y = 20;

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(18);
  doc.setTextColor(30, 58, 95);
  doc.text('LOAN AGREEMENT', pageW / 2, y, { align: 'center' });
  y += 7;
  doc.setFontSize(10);
  doc.setFont('helvetica', 'normal');
  doc.setTextColor(120, 120, 140);
  doc.text(`Reference: ${a.agreementNumber}`, pageW / 2, y, { align: 'center' });
  y += 4;
  doc.text(`Generated: ${a.generatedDate}`, pageW / 2, y, { align: 'center' });
  y += 8;
  line(margin, y, pageW - margin, y, [30, 58, 95]);
  y += 8;

  bodyText(`This Agreement is made on ${a.generatedDate}, between:`);
  y += 3;

  sectionTitle('Lender');
  field('Name:', a.lenderName);
  field('Phone:', a.lenderPhone);
  field('Address:', a.lenderAddress);
  y += 3;

  sectionTitle('Borrower');
  field('Name:', a.borrowerName);
  field('Phone:', a.borrowerPhone);
  field('Ghana Card No:', a.borrowerGhanaCard);
  field('Address:', a.borrowerAddress);
  field('Occupation:', a.borrowerOccupation);
  y += 3;

  sectionTitle('Loan Details');
  field('Loan Amount:', a.loanAmount);
  field('Interest Rate:', a.interestRate);
  field('Interest Amount:', a.interestAmount);
  field('Total Repayment:', a.totalRepayment);
  field('Date Funds Given:', a.dateLoanGiven);
  field('Due Date:', a.dueDate);
  field('Penalty Rate:', a.penaltyRate);
  field('Penalty Amount:', a.penaltyAmount);
  field('Amount After Penalty:', a.amountAfterPenalty);
  y += 3;

  sectionTitle('Witness');
  field('Name:', a.witnessName);
  field('Phone:', a.witnessPhone);
  field('Address:', a.witnessAddress);
  y += 5;

  addPage();
  sectionTitle('Terms and Conditions');

  bodyText(`The Lender agrees to lend the Borrower the sum of ${a.loanAmount} on ${a.dateLoanGiven}.`);
  y += 2;
  bodyText(`The Borrower agrees to repay the loan together with ${a.interestRate} interest, making a total repayment amount of ${a.totalRepayment}.`);
  y += 2;
  bodyText(`The repayment shall be made in full on or before ${a.dueDate}.`);
  y += 2;
  bodyText(`If the Borrower fails to repay the amount due by the agreed date, a ${a.penaltyRate} penalty shall be applied to the outstanding amount. The revised total amount payable after the penalty shall be ${a.amountAfterPenalty}.`);
  y += 2;
  bodyText(`In addition to the one-time penalty above, for as long as any part of the loan remains unpaid after the due date, a further ${a.interestRate} interest shall be charged on the outstanding principal balance for every additional ${a.cycleDaysLabel} (the same interval between the date the loan was given and the due date) that it remains unpaid, calculated only on the principal amount still owed at that time and not on interest already charged.`);
  y += 2;
  bodyText(`Should the Borrower fail to settle the outstanding amount after the due date, the Borrower agrees that the Lender may take lawful legal action to recover the debt, including any associated legal and recovery costs.`);
  y += 2;
  bodyText(`Both parties confirm that they have read, understood, and agreed to the terms of this Agreement.`);
  y += 6;

  line(margin, y, pageW - margin, y);
  y += 8;

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(13);
  doc.setTextColor(30, 58, 95);
  doc.text('SIGNATURES', pageW / 2, y, { align: 'center' });
  y += 8;

  signatureBlock('LENDER', a.lenderName);
  y += 2;
  signatureBlock('BORROWER', a.borrowerName);
  y += 2;
  signatureBlock('WITNESS', a.witnessName);

  const totalPages = pageNum.current;
  for (let i = 1; i <= totalPages; i++) {
    doc.setPage(i);
    doc.setFillColor(30, 58, 95);
    doc.rect(0, pageH - 10, pageW, 10, 'F');
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(9);
    doc.setTextColor(180, 200, 230);
    doc.text('CONFIDENTIAL \u2014 For authorized parties only', margin, pageH - 4);
    doc.text(`${a.agreementNumber}`, pageW - margin, pageH - 4, { align: 'right' });
  }

  doc.save(`${a.agreementNumber}.pdf`);
};

/* ============================================================
   DOCX GENERATOR  (previously src/utils/docxGenerator.js)
   Uses the docx UMD build — window.docx.*
   Defensive: if the library failed to load, throws a clear error
   instead of a silent/confusing failure.
   ============================================================ */

const generateDOCX = async (agreementData) => {
  if (!window.docx || !window.docx.Document || !window.docx.Packer) {
    throw new Error('DOCX library did not load. Try refreshing the page, or use PDF instead.');
  }
  const {
    Document, Packer, Paragraph, TextRun, AlignmentType,
    BorderStyle, ShadingType,
  } = window.docx;

  const navy = '1E3A5F';
  const lightBlue = 'EBF2FF';

  const heading = (text) =>
    new Paragraph({
      children: [new TextRun({ text, bold: true, size: 28, color: navy })],
      alignment: AlignmentType.CENTER,
      spacing: { after: 100 },
    });

  const subheading = (text) =>
    new Paragraph({
      children: [new TextRun({ text: text.toUpperCase(), bold: true, size: 18, color: navy })],
      shading: { type: ShadingType.SOLID, color: lightBlue, fill: lightBlue },
      spacing: { before: 200, after: 80 },
      border: { left: { style: BorderStyle.THICK, size: 6, color: navy } },
      indent: { left: 100 },
    });

  const fieldRow = (label, value) =>
    new Paragraph({
      children: [
        new TextRun({ text: `${label}  `, bold: true, size: 18, color: '888888' }),
        new TextRun({ text: value || '\u2014', size: 18 }),
      ],
      spacing: { after: 40 },
      indent: { left: 200 },
    });

  const bodyPara = (text) =>
    new Paragraph({
      children: [new TextRun({ text, size: 24 })],
      spacing: { after: 120, line: 360 },
      alignment: AlignmentType.JUSTIFIED,
    });

  const divider = () =>
    new Paragraph({
      border: { bottom: { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' } },
      spacing: { before: 100, after: 100 },
    });

  const signBlock = (role, name) => [
    new Paragraph({
      children: [new TextRun({ text: role, bold: true, size: 24, color: navy })],
      spacing: { before: 200, after: 60 },
    }),
    new Paragraph({
      children: [new TextRun({ text: `Name:  ${name}`, size: 22 })],
      spacing: { after: 80 },
    }),
    new Paragraph({
      children: [
        new TextRun({ text: 'Signature:  ', size: 22 }),
        new TextRun({ text: '___________________________________', size: 20, color: 'AAAAAA' }),
      ],
      spacing: { after: 80 },
    }),
    new Paragraph({
      children: [
        new TextRun({ text: 'Date:  ', size: 20 }),
        new TextRun({ text: '___________________________________', size: 20, color: 'AAAAAA' }),
      ],
      spacing: { after: 120 },
    }),
  ];

  const a = agreementData;

  const children = [
    new Paragraph({
      children: [new TextRun({ text: 'LOAN AGREEMENT', bold: true, size: 36, color: navy, allCaps: true })],
      alignment: AlignmentType.CENTER,
      spacing: { after: 80 },
    }),
    new Paragraph({
      children: [new TextRun({ text: `Reference: ${a.agreementNumber}`, size: 20, color: '666666' })],
      alignment: AlignmentType.CENTER,
      spacing: { after: 40 },
    }),
    new Paragraph({
      children: [new TextRun({ text: `Generated: ${a.generatedDate}`, size: 20, color: '666666' })],
      alignment: AlignmentType.CENTER,
      spacing: { after: 200 },
    }),
    divider(),

    bodyPara(`This Agreement is made on ${a.generatedDate}, between:`),

    subheading('Lender'),
    fieldRow('Name:', a.lenderName),
    fieldRow('Phone:', a.lenderPhone),
    fieldRow('Address:', a.lenderAddress),

    subheading('Borrower'),
    fieldRow('Name:', a.borrowerName),
    fieldRow('Phone:', a.borrowerPhone),
    fieldRow('Ghana Card No:', a.borrowerGhanaCard),
    fieldRow('Address:', a.borrowerAddress),
    fieldRow('Occupation:', a.borrowerOccupation),

    subheading('Loan Details'),
    fieldRow('Loan Amount:', a.loanAmount),
    fieldRow('Interest Rate:', a.interestRate),
    fieldRow('Interest Amount:', a.interestAmount),
    fieldRow('Total Repayment:', a.totalRepayment),
    fieldRow('Date Funds Given:', a.dateLoanGiven),
    fieldRow('Due Date:', a.dueDate),
    fieldRow('Penalty Rate:', a.penaltyRate),
    fieldRow('Penalty Amount:', a.penaltyAmount),
    fieldRow('Amount After Penalty:', a.amountAfterPenalty),

    subheading('Witness'),
    fieldRow('Name:', a.witnessName),
    fieldRow('Phone:', a.witnessPhone),
    fieldRow('Address:', a.witnessAddress),

    divider(),

    subheading('Terms and Conditions'),
    bodyPara(`The Lender agrees to lend the Borrower the sum of ${a.loanAmount} on ${a.dateLoanGiven}.`),
    bodyPara(`The Borrower agrees to repay the loan together with ${a.interestRate} interest, making a total repayment amount of ${a.totalRepayment}.`),
    bodyPara(`The repayment shall be made in full on or before ${a.dueDate}.`),
    bodyPara(`If the Borrower fails to repay the amount due by the agreed date, a ${a.penaltyRate} penalty shall be applied to the outstanding amount. The revised total amount payable after the penalty shall be ${a.amountAfterPenalty}.`),
    bodyPara(`In addition to the one-time penalty above, for as long as any part of the loan remains unpaid after the due date, a further ${a.interestRate} interest shall be charged on the outstanding principal balance for every additional ${a.cycleDaysLabel} (the same interval between the date the loan was given and the due date) that it remains unpaid, calculated only on the principal amount still owed at that time and not on interest already charged.`),
    bodyPara(`Should the Borrower fail to settle the outstanding amount after the due date, the Borrower agrees that the Lender may take lawful legal action to recover the debt, including any associated legal and recovery costs.`),
    bodyPara(`Both parties confirm that they have read, understood, and agreed to the terms of this Agreement.`),

    divider(),

    new Paragraph({
      children: [new TextRun({ text: 'SIGNATURES', bold: true, size: 26, color: navy })],
      alignment: AlignmentType.CENTER,
      spacing: { before: 200, after: 120 },
    }),

    ...signBlock('LENDER', a.lenderName),
    ...signBlock('BORROWER', a.borrowerName),
    ...signBlock('WITNESS', a.witnessName),
  ];

  const doc = new Document({
    sections: [{ properties: { page: { margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 } } }, children }],
  });

  const blob = await Packer.toBlob(doc);
  saveBlob(blob, `${a.agreementNumber}.docx`);
};

/* ============================================================
   ICON — thin wrapper around the Material Symbols icon font,
   used consistently across the rest of the StackUp Nest project.
   ============================================================ */

function Icon({ name, size = 14, className = '' }) {
  return (
    <span className={`material-symbols-rounded ${className}`} style={{ fontSize: size + 'px' }}>
      {name}
    </span>
  );
}

/* ============================================================
   TOAST  (previously src/components/Toast.jsx)
   ============================================================ */

function Toast({ message, type = 'success' }) {
  const styles = {
    success: 'bg-emerald-600 text-white',
    error: 'bg-red-600 text-white',
    info: 'bg-blue-600 text-white',
  };
  const iconName = type === 'success' ? 'check_circle' : type === 'error' ? 'error' : 'info';

  return (
    <div
      className={`fixed bottom-5 right-5 z-50 flex items-center gap-2.5 px-4 py-3 rounded-xl shadow-xl text-sm font-medium ${styles[type]}`}
      style={{ animation: 'slideUp 0.25s ease' }}
    >
      <Icon name={iconName} size={16} />
      {message}
    </div>
  );
}

/* ============================================================
   HOME PAGE  (previously src/components/HomePage.jsx)
   ============================================================ */

function HomePage({ onGetStarted }) {
  return (
    <div className="min-h-screen bg-gradient-to-br from-blue-50 via-white to-purple-50 dark:from-gray-950 dark:via-gray-900 dark:to-purple-950 overflow-hidden">
      <div className="absolute top-0 left-0 w-96 h-96 bg-blue-200 rounded-full mix-blend-multiply filter blur-3xl opacity-20 dark:opacity-10 animate-blob"></div>
      <div className="absolute top-0 right-0 w-96 h-96 bg-purple-200 rounded-full mix-blend-multiply filter blur-3xl opacity-20 dark:opacity-10 animate-blob animation-delay-2000"></div>
      <div className="absolute -bottom-8 left-20 w-96 h-96 bg-pink-200 rounded-full mix-blend-multiply filter blur-3xl opacity-20 dark:opacity-10 animate-blob animation-delay-4000"></div>

      <div className="relative z-10">
        <nav className="px-4 py-4 sm:px-6 sm:py-6 flex justify-between items-center">
          <div className="flex items-center gap-2">
            <div className="w-10 h-10 rounded-lg bg-gradient-to-br from-blue-600 to-purple-600 flex items-center justify-center">
              <Icon name="description" size={20} className="text-white" />
            </div>
            <span className="font-bold text-xl text-gray-900 dark:text-white">Loan Agreement Generator</span>
          </div>
          <button
            onClick={onGetStarted}
            className="px-6 py-2 rounded-lg bg-gradient-to-r from-blue-600 to-purple-600 text-white font-semibold text-sm hover:shadow-lg hover:from-blue-700 hover:to-purple-700 transition-all duration-300 transform hover:scale-105"
          >
            Get Started
          </button>
        </nav>

        <section className="max-w-6xl mx-auto px-4 py-16 sm:py-24 text-center">
          <div className="space-y-6 mb-12">
            <div className="inline-block">
              <span className="px-4 py-2 rounded-full bg-blue-100 dark:bg-blue-900 text-blue-600 dark:text-blue-300 text-sm font-semibold">
                Fast &amp; Simple
              </span>
            </div>

            <h1 className="text-5xl sm:text-6xl lg:text-7xl font-bold text-gray-900 dark:text-white leading-tight">
              Create Loan Agreements
              <br />
              <span className="bg-gradient-to-r from-blue-600 to-purple-600 bg-clip-text text-transparent">
                in Seconds
              </span>
            </h1>

            <p className="text-lg sm:text-xl text-gray-600 dark:text-gray-300 max-w-2xl mx-auto leading-relaxed">
              Generate professional, ready-to-sign loan agreements instantly. Fill in the details and go.
            </p>

            <div className="flex flex-col sm:flex-row gap-4 justify-center pt-4">
              <button
                onClick={onGetStarted}
                className="px-8 py-4 rounded-lg bg-gradient-to-r from-blue-600 to-purple-600 text-white font-semibold text-base hover:shadow-2xl hover:from-blue-700 hover:to-purple-700 transition-all duration-300 transform hover:scale-105 flex items-center justify-center gap-2 group"
              >
                Create Agreement Now
                <Icon name="arrow_forward" size={18} className="group-hover:translate-x-1 transition-transform" />
              </button>
            </div>
          </div>

          <div className="mt-16 relative">
            <div className="absolute inset-0 bg-gradient-to-r from-blue-600 to-purple-600 rounded-2xl blur-2xl opacity-20 dark:opacity-10"></div>
            <div className="relative bg-white dark:bg-gray-800 rounded-2xl shadow-2xl p-8 border border-gray-200 dark:border-gray-700">
              <div className="grid grid-cols-3 gap-4 text-center">
                <div>
                  <div className="text-3xl font-bold text-blue-600 dark:text-blue-400">30s</div>
                  <p className="text-sm text-gray-600 dark:text-gray-400 mt-2">Average Time</p>
                </div>
                <div className="border-l border-r border-gray-200 dark:border-gray-700">
                  <div className="text-3xl font-bold text-purple-600 dark:text-purple-400">100%</div>
                  <p className="text-sm text-gray-600 dark:text-gray-400 mt-2">Professional</p>
                </div>
                <div>
                  <div className="text-3xl font-bold text-pink-600 dark:text-pink-400">Any time</div>
                  <p className="text-sm text-gray-600 dark:text-gray-400 mt-2">Use Anytime</p>
                </div>
              </div>
            </div>
          </div>
        </section>

        <section className="max-w-6xl mx-auto px-4 py-20">
          <h2 className="text-3xl sm:text-4xl font-bold text-center text-gray-900 dark:text-white mb-16">
            Why Use This Tool?
          </h2>

          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6">
            <FeatureCard icon="bolt" color="blue" title="Fast" text="Generate complete agreements in seconds, not hours. Save time on paperwork." />
            <FeatureCard icon="shield" color="purple" title="Consistent" text="Every agreement follows the same structure and terms, every time." />
            <FeatureCard icon="description" color="pink" title="Easy Export" text="Download as PDF or Word, or print directly. Share with anyone, anywhere." />
            <FeatureCard icon="schedule" color="amber" title="History Tracking" text="Keep track of all your generated agreements. Edit and reuse anytime." />
          </div>
        </section>

        <section className="max-w-4xl mx-auto px-4 py-20">
          <div className="bg-gradient-to-r from-blue-600 to-purple-600 rounded-2xl p-12 text-center relative overflow-hidden">
            <div className="absolute top-0 right-0 w-48 h-48 bg-white opacity-10 rounded-full -mr-24 -mt-24"></div>
            <div className="relative z-10">
              <h2 className="text-4xl font-bold text-white mb-4">Ready to Get Started?</h2>
              <p className="text-xl text-blue-100 mb-8">Create your first agreement today</p>
              <button
                onClick={onGetStarted}
                className="px-8 py-4 rounded-lg bg-white text-blue-600 font-semibold text-base hover:bg-gray-100 transition-all duration-300 transform hover:scale-105 inline-flex items-center gap-2 group"
              >
                Start Creating Now
                <Icon name="arrow_forward" size={18} className="group-hover:translate-x-1 transition-transform" />
              </button>
            </div>
          </div>
        </section>

        <footer className="border-t border-gray-200 dark:border-gray-800 py-8 mt-20">
          <div className="max-w-6xl mx-auto px-4 text-center text-gray-600 dark:text-gray-400 text-sm">
            <p>StackUp Nest \u2014 Loan Agreement Generator</p>
          </div>
        </footer>
      </div>
    </div>
  );
}

function FeatureCard({ icon, color, title, text }) {
  const colorMap = {
    blue: 'bg-blue-100 dark:bg-blue-900 text-blue-600 dark:text-blue-400',
    purple: 'bg-purple-100 dark:bg-purple-900 text-purple-600 dark:text-purple-400',
    pink: 'bg-pink-100 dark:bg-pink-900 text-pink-600 dark:text-pink-400',
    amber: 'bg-amber-100 dark:bg-amber-900 text-amber-600 dark:text-amber-400',
  };
  return (
    <div className="group">
      <div className="bg-white dark:bg-gray-800 rounded-xl p-8 border border-gray-200 dark:border-gray-700 hover:shadow-xl transition-all duration-300 h-full">
        <div className={`w-12 h-12 rounded-lg flex items-center justify-center mb-4 group-hover:scale-110 transition-transform ${colorMap[color]}`}>
          <Icon name={icon} size={22} />
        </div>
        <h3 className="text-lg font-semibold text-gray-900 dark:text-white mb-2">{title}</h3>
        <p className="text-gray-600 dark:text-gray-400 text-sm">{text}</p>
      </div>
    </div>
  );
}

/* ============================================================
   LOAN FORM  (previously src/components/LoanForm.jsx)
   react-hook-form removed in favor of plain useState — one less
   external dependency, same validation behavior.
   ============================================================ */

const DEFAULT_VALUES = {
  lenderName: 'Richmond Makafui Gamor',
  lenderPhone: '',
  lenderAddress: '',
  borrowerName: '',
  borrowerPhone: '',
  borrowerGhanaCard: '',
  borrowerAddress: '',
  borrowerOccupation: '',
  loanAmount: '',
  interestRate: '',
  dateLoanGiven: '',
  dueDate: '',
  penaltyRate: '15',
  witnessName: '',
  witnessPhone: '',
  witnessAddress: '',
};

const REQUIRED_FIELDS = [
  'lenderName', 'lenderPhone', 'lenderAddress',
  'borrowerName', 'borrowerPhone', 'borrowerGhanaCard', 'borrowerAddress', 'borrowerOccupation',
  'loanAmount', 'interestRate', 'dateLoanGiven', 'dueDate', 'penaltyRate',
  'witnessName', 'witnessPhone', 'witnessAddress',
];

function validateLoanForm(values) {
  const errors = {};
  REQUIRED_FIELDS.forEach((name) => {
    if (values[name] === undefined || values[name] === null || String(values[name]).trim() === '') {
      errors[name] = 'This field is required';
    }
  });
  if (values.loanAmount !== '' && parseFloat(values.loanAmount) <= 0) {
    errors.loanAmount = 'Must be greater than 0';
  }
  if (values.interestRate !== '' && parseFloat(values.interestRate) < 0) {
    errors.interestRate = 'Cannot be negative';
  }
  if (values.penaltyRate !== '' && parseFloat(values.penaltyRate) < 0) {
    errors.penaltyRate = 'Cannot be negative';
  }
  return errors;
}

function InputField({ label, name, values, onChange, errors, placeholder, type = 'text', icon }) {
  return (
    <div>
      {/* Was an unlinked <label>, so screen readers announced the input as
          unlabelled and clicking the label did nothing. */}
      <label className="form-label" htmlFor={`lag-${name}`}>{label}</label>
      <div className="relative">
        {icon && (
          <span className="absolute left-3 top-1/2 -translate-y-1/2 text-gray-400">
            <Icon name={icon} size={15} />
          </span>
        )}
        <input
          id={`lag-${name}`}
          name={name}
          type={type}
          placeholder={placeholder}
          value={values[name]}
          onChange={(e) => onChange(name, e.target.value)}
          aria-invalid={errors[name] ? 'true' : 'false'}
          aria-describedby={errors[name] ? `lag-${name}-error` : undefined}
          className={`form-input ${icon ? 'pl-9' : ''} ${errors[name] ? 'border-red-400 focus:ring-red-400' : ''}`}
        />
      </div>
      {errors[name] && <p id={`lag-${name}-error`} role="alert" className="text-red-500 text-xs mt-1">{errors[name]}</p>}
    </div>
  );
}

function SectionCard({ title, icon, color = 'blue', children }) {
  const colors = {
    blue: 'text-blue-600 bg-blue-50 dark:bg-blue-900/20 dark:text-blue-400',
    purple: 'text-purple-600 bg-purple-50 dark:bg-purple-900/20 dark:text-purple-400',
    green: 'text-emerald-600 bg-emerald-50 dark:bg-emerald-900/20 dark:text-emerald-400',
    orange: 'text-orange-600 bg-orange-50 dark:bg-orange-900/20 dark:text-orange-400',
  };
  return (
    <div className="card overflow-hidden">
      <div className="section-header">
        <div className={`w-8 h-8 rounded-lg flex items-center justify-center ${colors[color]}`}>
          <Icon name={icon} size={17} />
        </div>
        <h3 className="font-semibold text-gray-800 dark:text-gray-100 text-sm">{title}</h3>
      </div>
      <div className="p-5 grid grid-cols-1 sm:grid-cols-2 gap-4">{children}</div>
    </div>
  );
}

function CalcRow({ label, value, highlight = false, accent = false }) {
  return (
    <div className={`calc-row border-b border-gray-100 dark:border-gray-700/50 last:border-0 ${highlight ? 'font-semibold' : ''}`}>
      <span className={`text-xs ${highlight ? 'text-gray-700 dark:text-gray-200' : 'text-gray-500 dark:text-gray-400'}`}>{label}</span>
      <span className={`font-mono text-xs ${accent ? 'text-blue-600 dark:text-blue-400 font-bold' : highlight ? 'text-gray-900 dark:text-white' : 'text-gray-700 dark:text-gray-300'}`}>{value}</span>
    </div>
  );
}

function LoanForm({ onGenerated, showToast, initialData, onEditConsumed }) {
  const [values, setValues] = useState(DEFAULT_VALUES);
  const [errors, setErrors] = useState({});
  const [submitting, setSubmitting] = useState(false);

  useEffect(() => {
    if (initialData) {
      setValues({ ...DEFAULT_VALUES, ...initialData });
      if (onEditConsumed) onEditConsumed();
      return;
    }
    const draft = loadDraft();
    if (draft) {
      const { savedAt, ...fields } = draft;
      setValues((v) => ({ ...v, ...fields }));
    }
  }, [initialData]);

  const handleChange = (name, val) => {
    setValues((v) => ({ ...v, [name]: val }));
    if (errors[name]) setErrors((e) => ({ ...e, [name]: undefined }));
  };

  const calcs = calculateLoan(values.loanAmount, values.interestRate, values.penaltyRate);

  const handleReset = () => {
    setValues(DEFAULT_VALUES);
    setErrors({});
    clearDraft();
    showToast('Form cleared', 'info');
  };

  const handleSaveDraft = () => {
    saveDraft(values);
    showToast('Draft saved locally');
  };

  const handleSubmit = (e) => {
    e.preventDefault();
    const validationErrors = validateLoanForm(values);
    if (Object.keys(validationErrors).length > 0) {
      setErrors(validationErrors);
      showToast('Please fill in all required fields', 'error');
      return;
    }

    setSubmitting(true);
    const history = getAgreementHistory();
    const agreementNumber = generateAgreementNumber(history);
    const agreement = buildAgreementText(values, calcs, agreementNumber);

    saveAgreementToHistory({
      id: Date.now().toString(),
      agreementNumber,
      createdAt: new Date().toISOString(),
      borrowerName: values.borrowerName,
      loanAmount: values.loanAmount,
      formData: values,
      ...agreement,
    });

    clearDraft();
    setSubmitting(false);
    onGenerated(agreement);
  };

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between">
        <h2 className="text-base font-bold text-gray-900 dark:text-white">New Agreement</h2>
        <div className="flex items-center gap-2">
          <button type="button" onClick={handleSaveDraft} className="btn-secondary text-xs py-1.5 px-3">
            <Icon name="save" size={13} />
            Save Draft
          </button>
          <button type="button" onClick={handleReset} className="btn-secondary text-xs py-1.5 px-3">
            <Icon name="restart_alt" size={13} />
            Reset
          </button>
        </div>
      </div>

      <form onSubmit={handleSubmit} className="space-y-4">
        <SectionCard title="Lender Details" icon="person" color="blue">
          <div className="sm:col-span-2">
            <InputField label="Full Name" name="lenderName" values={values} onChange={handleChange} errors={errors} icon="person" placeholder="e.g. Richmond Makafui Gamor" />
          </div>
          <InputField label="Phone Number" name="lenderPhone" values={values} onChange={handleChange} errors={errors} icon="call" placeholder="+233 XX XXX XXXX" />
          <InputField label="Address" name="lenderAddress" values={values} onChange={handleChange} errors={errors} icon="location_on" placeholder="Accra, Ghana" />
        </SectionCard>

        <SectionCard title="Borrower Details" icon="group" color="purple">
          <div className="sm:col-span-2">
            <InputField label="Full Name" name="borrowerName" values={values} onChange={handleChange} errors={errors} icon="person" placeholder="Borrower's full name" />
          </div>
          <InputField label="Phone Number" name="borrowerPhone" values={values} onChange={handleChange} errors={errors} icon="call" placeholder="+233 XX XXX XXXX" />
          <InputField label="Ghana Card Number" name="borrowerGhanaCard" values={values} onChange={handleChange} errors={errors} icon="credit_card" placeholder="GHA-XXXXXXXXX-X" />
          <div className="sm:col-span-2">
            <InputField label="Residential Address" name="borrowerAddress" values={values} onChange={handleChange} errors={errors} icon="location_on" placeholder="Borrower's home address" />
          </div>
          <div className="sm:col-span-2">
            <InputField label="Occupation" name="borrowerOccupation" values={values} onChange={handleChange} errors={errors} icon="work" placeholder="e.g. Teacher, Trader, Nurse" />
          </div>
        </SectionCard>

        <SectionCard title="Loan Details" icon="attach_money" color="green">
          <InputField label="Loan Amount (GHS)" name="loanAmount" values={values} onChange={handleChange} errors={errors} icon="attach_money" type="number" placeholder="e.g. 5000" />
          <InputField label="Interest Rate (%)" name="interestRate" values={values} onChange={handleChange} errors={errors} icon="percent" type="number" placeholder="e.g. 10" />
          <InputField label="Date Loan Is Given" name="dateLoanGiven" values={values} onChange={handleChange} errors={errors} icon="calendar_month" type="date" />
          <InputField label="Due Date" name="dueDate" values={values} onChange={handleChange} errors={errors} icon="calendar_month" type="date" />
          <div className="sm:col-span-2">
            <InputField label="Penalty Rate (%)" name="penaltyRate" values={values} onChange={handleChange} errors={errors} icon="percent" type="number" placeholder="e.g. 15" />
          </div>

          {calcs.principal > 0 && (
            <div className="sm:col-span-2 bg-gray-50 dark:bg-gray-900/50 rounded-xl p-4 border border-gray-200 dark:border-gray-700">
              <div className="flex items-center gap-2 mb-3">
                <Icon name="calculate" size={14} className="text-blue-500" />
                <span className="text-xs font-bold text-gray-600 dark:text-gray-300 uppercase tracking-wider">Live Calculations</span>
              </div>
              <div className="space-y-0.5">
                <CalcRow label="Principal" value={formatGHS(calcs.principal)} />
                <CalcRow label={`Interest (${values.interestRate || 0}%)`} value={formatGHS(calcs.interestAmount)} />
                <CalcRow label="Total Repayment" value={formatGHS(calcs.totalRepayment)} highlight />
                <CalcRow label={`Penalty (${values.penaltyRate || 0}%)`} value={formatGHS(calcs.penaltyAmount)} />
                <CalcRow label="Amount After Penalty" value={formatGHS(calcs.amountAfterPenalty)} highlight accent />
              </div>
            </div>
          )}
        </SectionCard>

        <SectionCard title="Witness Details" icon="person" color="orange">
          <div className="sm:col-span-2">
            <InputField label="Full Name" name="witnessName" values={values} onChange={handleChange} errors={errors} icon="person" placeholder="Witness full name" />
          </div>
          <InputField label="Phone Number" name="witnessPhone" values={values} onChange={handleChange} errors={errors} icon="call" placeholder="+233 XX XXX XXXX" />
          <InputField label="Address" name="witnessAddress" values={values} onChange={handleChange} errors={errors} icon="location_on" placeholder="Witness address" />
        </SectionCard>

        <button type="submit" disabled={submitting} className="btn-primary w-full justify-center py-3 text-sm">
          <Icon name="bolt" size={16} />
          {submitting ? 'Generating\u2026' : 'Generate Agreement'}
        </button>
      </form>
    </div>
  );
}

/* ============================================================
   AGREEMENT PREVIEW  (previously src/components/AgreementPreview.jsx)
   ============================================================ */

function DocSection({ title, children }) {
  return (
    <div className="mb-5">
      <div className="text-xs font-bold uppercase tracking-widest px-3 py-1.5 rounded mb-2 border-l-4 bg-[#f0f4ff] dark:bg-blue-900/20 text-[#1e3a5f] dark:text-blue-300 border-[#1e3a5f] dark:border-blue-400">
        {title}
      </div>
      <div className="space-y-1 pl-3">{children}</div>
    </div>
  );
}

function DocField({ label, value }) {
  return (
    <div className="flex gap-2 text-sm">
      <strong className="text-gray-500 dark:text-gray-400 text-xs uppercase tracking-wide min-w-[130px]">{label}:</strong>
      <span className="text-gray-800 dark:text-gray-200">{value || '\u2014'}</span>
    </div>
  );
}

function SigBlock({ role, name }) {
  return (
    <div>
      <p className="font-bold text-[#1e3a5f] dark:text-blue-300 text-sm mb-2">{role}</p>
      <p className="text-sm text-gray-700 dark:text-gray-300 mb-3">Name: {name}</p>
      <div className="flex items-end gap-2 mb-2">
        <span className="text-sm text-gray-600 dark:text-gray-400 whitespace-nowrap">Signature:</span>
        <span className="flex-1 border-b border-gray-400 dark:border-gray-600 h-5" />
      </div>
      <div className="flex items-end gap-2">
        <span className="text-sm text-gray-600 dark:text-gray-400 whitespace-nowrap">Date:</span>
        <span className="w-40 border-b border-gray-400 dark:border-gray-600 h-5" />
      </div>
    </div>
  );
}

function AgreementPreview({ agreement, showToast, embedded }) {
  const [loadingPDF, setLoadingPDF] = useState(false);
  const [loadingDOCX, setLoadingDOCX] = useState(false);
  const [copied, setCopied] = useState(false);
  const [returned, setReturned] = useState(false);

  const handlePDF = async () => {
    if (!agreement) return;
    setLoadingPDF(true);
    try {
      generatePDF(agreement);
      showToast('PDF downloaded successfully!');
    } catch (e) {
      showToast(e.message || 'Failed to generate PDF', 'error');
      console.error(e);
    } finally {
      setLoadingPDF(false);
    }
  };

  const handleDOCX = async () => {
    if (!agreement) return;
    setLoadingDOCX(true);
    try {
      await generateDOCX(agreement);
      showToast('Word document downloaded!');
    } catch (e) {
      showToast(e.message || 'Failed to generate DOCX', 'error');
      console.error(e);
    } finally {
      setLoadingDOCX(false);
    }
  };

  const handleCopy = async () => {
    if (!agreement) return;
    try {
      await navigator.clipboard.writeText(getAgreementBodyText(agreement));
      setCopied(true);
      showToast('Agreement text copied!');
      setTimeout(() => setCopied(false), 2000);
    } catch {
      showToast('Copy failed', 'error');
    }
  };

  const handlePrint = () => {
    if (!agreement) return;
    const printContent = document.getElementById('print-area');
    if (!printContent) return;
    const w = window.open('', '_blank');
    w.document.write(`
      <html>
        <head>
          <title>${agreement.agreementNumber}</title>
          <style>
            body { font-family: Georgia, serif; margin: 40px; color: #111; line-height: 1.8; }
            h1 { text-align: center; letter-spacing: 0.1em; color: #1e3a5f; }
            .ref { text-align: center; color: #888; font-size: 12px; margin-bottom: 24px; }
            .section-title { background: #f0f4ff; padding: 6px 12px; font-size: 11px; font-weight: bold; text-transform: uppercase; letter-spacing: 0.08em; color: #1e3a5f; margin-top: 20px; }
            .field { margin: 6px 0 6px 16px; font-size: 13px; }
            .field strong { color: #666; margin-right: 8px; }
            .terms p { font-size: 13px; margin-bottom: 12px; text-align: justify; }
            .sig { margin-top: 20px; }
            .sig-role { font-weight: bold; color: #1e3a5f; }
            .sig-line { margin: 8px 0; font-size: 13px; }
            .sig-line span { display: inline-block; width: 220px; border-bottom: 1px solid #333; margin-left: 8px; }
            hr { border: none; border-top: 1px solid #ddd; margin: 20px 0; }
            @page { margin: 1.5cm; }
          </style>
        </head>
        <body>${printContent.innerHTML}</body>
      </html>
    `);
    w.document.close();
    w.focus();
    setTimeout(() => { w.print(); w.close(); }, 300);
  };

  // Sends the finished agreement back to the window that opened this
  // popup. '*' targetOrigin is safe here — the receiver verifies via
  // event.source (the exact window), since Apps Script serves HtmlService
  // pages from an unpredictable sandboxed origin, not a matchable one.
  const handleReturn = () => {
    if (!agreement || !embedded) return;
    window.opener.postMessage({ type: 'stackupnest:agreement-generated', data: agreement }, '*');
    setReturned(true);
    showToast('Sent back to the loan form — you can close this window');
    setTimeout(() => window.close(), 1200);
  };

  if (!agreement) {
    return (
      <div className="card flex flex-col items-center justify-center min-h-[500px] text-center p-8">
        <div className="w-16 h-16 rounded-2xl bg-blue-50 dark:bg-blue-900/20 flex items-center justify-center mb-4">
          <Icon name="description" size={30} className="text-blue-400" />
        </div>
        <h3 className="text-base font-semibold text-gray-700 dark:text-gray-300 mb-2">No agreement yet</h3>
        <p className="text-sm text-gray-400 dark:text-gray-500 max-w-xs">
          Fill in the form on the left and click <strong>Generate Agreement</strong> to preview the document here.
        </p>
      </div>
    );
  }

  const a = agreement;

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between">
        <div className="flex items-center gap-2">
          <Icon name="check_circle" size={17} className="text-emerald-500" />
          <h2 className="text-base font-bold text-gray-900 dark:text-white">Agreement Ready</h2>
        </div>
        <div className="flex items-center gap-2 flex-wrap justify-end">
          {embedded && (
            <button onClick={handleReturn} className="btn-primary text-xs py-1.5 px-3 bg-emerald-600 hover:bg-emerald-700">
              <Icon name={returned ? 'check_circle' : 'keyboard_return'} size={13} />
              {returned ? 'Sent \u2014 Send Again' : 'Save & Return to Dashboard'}
            </button>
          )}
          <button onClick={handleCopy} className="btn-secondary text-xs py-1.5 px-3">
            <Icon name={copied ? 'check_circle' : 'content_copy'} size={13} className={copied ? 'text-emerald-500' : ''} />
            {copied ? 'Copied!' : 'Copy Text'}
          </button>
          <button onClick={handlePrint} className="btn-secondary text-xs py-1.5 px-3">
            <Icon name="print" size={13} />
            Print
          </button>
          <button onClick={handleDOCX} disabled={loadingDOCX} className="btn-secondary text-xs py-1.5 px-3">
            <Icon name="description" size={13} />
            {loadingDOCX ? 'Generating\u2026' : 'DOCX'}
          </button>
          <button onClick={handlePDF} disabled={loadingPDF} className="btn-primary text-xs py-1.5 px-3">
            <Icon name="download" size={13} />
            {loadingPDF ? 'Generating\u2026' : 'PDF'}
          </button>
        </div>
      </div>

      <div className="card overflow-hidden">
        <div className="section-header">
          <Icon name="visibility" size={17} className="text-gray-400" />
          <span className="text-sm font-semibold text-gray-700 dark:text-gray-200">Document Preview</span>
          <span className="ml-auto font-mono text-xs text-blue-600 dark:text-blue-400 bg-blue-50 dark:bg-blue-900/20 px-2 py-0.5 rounded">{a.agreementNumber}</span>
        </div>

        <div id="print-area" className="p-6 sm:p-8 bg-white dark:bg-gray-900 text-gray-900 dark:text-gray-100 text-sm leading-relaxed max-h-[72vh] overflow-y-auto">
          <h1 className="text-center text-xl font-bold tracking-widest text-[#1e3a5f] dark:text-blue-300 mb-1 font-serif">LOAN AGREEMENT</h1>
          <div className="text-center text-xs text-gray-400 mb-1">Reference: {a.agreementNumber}</div>
          <div className="text-center text-xs text-gray-400 mb-6">Generated: {a.generatedDate}</div>
          <hr className="border-[#1e3a5f]/20 mb-6" />

          <p className="mb-6 text-sm leading-loose">
            This Agreement is made on <strong>{a.generatedDate}</strong>, between:
          </p>

          <DocSection title="Lender">
            <DocField label="Name" value={a.lenderName} />
            <DocField label="Phone" value={a.lenderPhone} />
            <DocField label="Address" value={a.lenderAddress} />
          </DocSection>

          <DocSection title="Borrower">
            <DocField label="Name" value={a.borrowerName} />
            <DocField label="Phone Number" value={a.borrowerPhone} />
            <DocField label="Ghana Card Number" value={a.borrowerGhanaCard} />
            <DocField label="Address" value={a.borrowerAddress} />
            <DocField label="Occupation" value={a.borrowerOccupation} />
          </DocSection>

          <DocSection title="Loan Details">
            <DocField label="Loan Amount" value={a.loanAmount} />
            <DocField label="Interest Rate" value={a.interestRate} />
            <DocField label="Interest Amount" value={a.interestAmount} />
            <DocField label="Total Repayment" value={a.totalRepayment} />
            <DocField label="Date Funds Given" value={a.dateLoanGiven} />
            <DocField label="Due Date" value={a.dueDate} />
            <DocField label="Penalty Rate" value={a.penaltyRate} />
            <DocField label="Penalty Amount" value={a.penaltyAmount} />
            <DocField label="Amount After Penalty" value={a.amountAfterPenalty} />
          </DocSection>

          <DocSection title="Witness">
            <DocField label="Name" value={a.witnessName} />
            <DocField label="Phone" value={a.witnessPhone} />
            <DocField label="Address" value={a.witnessAddress} />
          </DocSection>

          <hr className="border-gray-200 dark:border-gray-700 my-6" />

          <div className="space-y-4 text-sm leading-loose font-serif text-gray-800 dark:text-gray-200">
            <p>The Lender agrees to lend the Borrower the sum of <strong>{a.loanAmount}</strong> on <strong>{a.dateLoanGiven}</strong>.</p>
            <p>The Borrower agrees to repay the loan together with <strong>{a.interestRate}</strong> interest, making a total repayment amount of <strong>{a.totalRepayment}</strong>.</p>
            <p>The repayment shall be made in full on or before <strong>{a.dueDate}</strong>.</p>
            <p>If the Borrower fails to repay the amount due by the agreed date, a <strong>{a.penaltyRate}</strong> penalty shall be applied to the outstanding amount. The revised total amount payable after the penalty shall be <strong>{a.amountAfterPenalty}</strong>.</p>
            <p>In addition to the one-time penalty above, for as long as any part of the loan remains unpaid after the due date, a further <strong>{a.interestRate}</strong> interest shall be charged on the outstanding principal balance for every additional <strong>{a.cycleDaysLabel}</strong> (the same interval between the date the loan was given and the due date) that it remains unpaid, calculated only on the principal amount still owed at that time and not on interest already charged.</p>
            <p>Should the Borrower fail to settle the outstanding amount after the due date, the Borrower agrees that the Lender may take lawful legal action to recover the debt, including any associated legal and recovery costs.</p>
            <p>Both parties confirm that they have read, understood, and agreed to the terms of this Agreement.</p>
          </div>

          <hr className="border-gray-200 dark:border-gray-700 my-6" />

          <h2 className="text-center font-bold tracking-widest text-[#1e3a5f] dark:text-blue-300 text-sm mb-6">SIGNATURES</h2>
          <div className="grid grid-cols-1 gap-8">
            <SigBlock role="LENDER" name={a.lenderName} />
            <SigBlock role="BORROWER" name={a.borrowerName} />
            <SigBlock role="WITNESS" name={a.witnessName} />
          </div>
        </div>
      </div>
    </div>
  );
}

/* ============================================================
   HISTORY PANEL  (previously src/components/HistoryPanel.jsx)
   ============================================================ */

function DetailSection({ title, icon, children }) {
  return (
    <div>
      <div className="flex items-center gap-2 mb-2">
        <Icon name={icon} size={14} className="text-blue-500" />
        <span className="text-xs font-bold text-gray-500 dark:text-gray-400 uppercase tracking-wider">{title}</span>
      </div>
      <div className="bg-gray-50 dark:bg-gray-900/50 rounded-xl p-3 space-y-2 border border-gray-100 dark:border-gray-700/50">
        {children}
      </div>
    </div>
  );
}

function DetailRow({ label, value, mono = false, highlight = false }) {
  return (
    <div className="flex items-center justify-between gap-4 text-xs">
      <span className="text-gray-500 dark:text-gray-400 shrink-0">{label}</span>
      <span className={`text-right ${highlight ? 'font-bold text-blue-600 dark:text-blue-400' : mono ? 'font-mono text-gray-800 dark:text-gray-200' : 'text-gray-800 dark:text-gray-200'}`}>
        {value || '\u2014'}
      </span>
    </div>
  );
}

function HistoryPanel({ showToast, onEdit }) {
  const [agreements, setAgreements] = useState([]);
  const [search, setSearch] = useState('');
  const [selected, setSelected] = useState(null);

  const load = () => setAgreements(getAgreementHistory());

  useEffect(() => { load(); }, []);

  const filtered = agreements.filter((a) => {
    const q = search.toLowerCase();
    return (
      (a.borrowerName && a.borrowerName.toLowerCase().includes(q)) ||
      (a.agreementNumber && a.agreementNumber.toLowerCase().includes(q)) ||
      String(a.loanAmount || '').includes(q)
    );
  });

  const handleDelete = (id, e) => {
    e.stopPropagation();
    if (!window.confirm('Delete this agreement from history?')) return;
    deleteAgreementFromHistory(id);
    load();
    if (selected && selected.id === id) setSelected(null);
    showToast('Agreement deleted', 'info');
  };

  const handleEdit = (agreement) => {
    onEdit(agreement.formData);
    showToast('Agreement loaded for editing', 'info');
  };

  return (
    <div className="grid grid-cols-1 lg:grid-cols-5 gap-4">
      <div className="lg:col-span-2 space-y-3">
        <div className="flex items-center justify-between">
          <h2 className="text-base font-bold text-gray-900 dark:text-white">Agreement History</h2>
          <span className="text-xs text-gray-400 bg-gray-100 dark:bg-gray-800 px-2 py-0.5 rounded-full">{agreements.length} total</span>
        </div>

        <div className="relative">
          <span className="absolute left-3 top-1/2 -translate-y-1/2 text-gray-400">
            <Icon name="search" size={15} />
          </span>
          <input
            type="text"
            placeholder="Search by name or reference\u2026"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            className="form-input pl-9 text-xs"
          />
        </div>

        <div className="space-y-2">
          {filtered.length === 0 ? (
            <div className="card flex flex-col items-center justify-center py-12 text-center">
              <Icon name="inbox" size={30} className="text-gray-300 dark:text-gray-600 mb-3" />
              <p className="text-sm text-gray-400 dark:text-gray-500">{search ? 'No results found' : 'No agreements saved yet'}</p>
            </div>
          ) : (
            filtered.map((a) => (
              <button
                key={a.id}
                onClick={() => setSelected(a)}
                className={`w-full text-left card p-4 hover:border-blue-300 dark:hover:border-blue-700 transition-all ${
                  selected && selected.id === a.id ? 'border-blue-400 dark:border-blue-600 ring-1 ring-blue-400 dark:ring-blue-600' : ''
                }`}
              >
                <div className="flex items-start justify-between gap-2">
                  <div className="flex items-center gap-3 min-w-0">
                    <div className="w-8 h-8 rounded-lg bg-blue-50 dark:bg-blue-900/30 flex items-center justify-center flex-shrink-0">
                      <Icon name="description" size={15} className="text-blue-500" />
                    </div>
                    <div className="min-w-0">
                      <p className="text-sm font-semibold text-gray-800 dark:text-gray-100 truncate">{a.borrowerName}</p>
                      <p className="text-xs text-gray-400 dark:text-gray-500 font-mono">{a.agreementNumber}</p>
                    </div>
                  </div>
                  <div className="flex items-center gap-1 flex-shrink-0">
                    <button
                      onClick={(e) => handleDelete(a.id, e)}
                      className="w-6 h-6 rounded flex items-center justify-center text-gray-300 dark:text-gray-600 hover:text-red-500 dark:hover:text-red-400 hover:bg-red-50 dark:hover:bg-red-900/20 transition-colors"
                    >
                      <Icon name="delete" size={13} />
                    </button>
                    <Icon name="chevron_right" size={15} className="text-gray-300 dark:text-gray-600" />
                  </div>
                </div>
                <div className="flex items-center gap-3 mt-2 pl-11">
                  <span className="text-xs text-gray-500 dark:text-gray-400 font-mono font-medium">{formatGHS(a.loanAmount)}</span>
                  <span className="text-xs text-gray-400 dark:text-gray-500">
                    {new Date(a.createdAt).toLocaleDateString('en-GH', { day: 'numeric', month: 'short', year: 'numeric' })}
                  </span>
                </div>
              </button>
            ))
          )}
        </div>
      </div>

      <div className="lg:col-span-3">
        {selected ? (
          <div className="card overflow-hidden sticky top-20">
            <div className="section-header justify-between">
              <div className="flex items-center gap-3">
                <div className="w-8 h-8 rounded-lg bg-blue-50 dark:bg-blue-900/30 flex items-center justify-center">
                  <Icon name="description" size={17} className="text-blue-500" />
                </div>
                <div>
                  <p className="text-sm font-bold text-gray-800 dark:text-gray-100">{selected.borrowerName}</p>
                  <p className="text-xs font-mono text-blue-500">{selected.agreementNumber}</p>
                </div>
              </div>
              <button onClick={() => handleEdit(selected)} className="btn-secondary text-xs py-1.5 px-3">
                <Icon name="edit" size={13} />
                Edit &amp; Re-generate
              </button>
            </div>

            <div className="p-5 max-h-[70vh] overflow-y-auto space-y-5">
              <DetailSection title="Borrower" icon="person">
                <DetailRow label="Name" value={selected.borrowerName} />
                <DetailRow label="Phone" value={selected.borrowerPhone} />
                <DetailRow label="Ghana Card" value={selected.borrowerGhanaCard} />
                <DetailRow label="Address" value={selected.borrowerAddress} />
                <DetailRow label="Occupation" value={selected.borrowerOccupation} />
              </DetailSection>

              <DetailSection title="Loan" icon="attach_money">
                <DetailRow label="Amount" value={formatGHS(selected.loanAmount)} mono />
                <DetailRow label="Interest Rate" value={selected.formData ? `${selected.formData.interestRate}%` : ''} />
                <DetailRow label="Total Repayment" value={selected.totalRepayment} mono />
                <DetailRow label="Penalty Rate" value={selected.formData ? `${selected.formData.penaltyRate}%` : ''} />
                <DetailRow label="Amount After Penalty" value={selected.amountAfterPenalty} mono highlight />
              </DetailSection>

              <DetailSection title="Dates" icon="calendar_month">
                <DetailRow label="Date Given" value={selected.dateLoanGiven} />
                <DetailRow label="Due Date" value={selected.dueDate} />
                <DetailRow label="Generated" value={new Date(selected.createdAt).toLocaleString('en-GH')} />
              </DetailSection>
            </div>
          </div>
        ) : (
          <div className="card flex flex-col items-center justify-center min-h-[300px] text-center p-8">
            <Icon name="description" size={30} className="text-gray-300 dark:text-gray-600 mb-3" />
            <p className="text-sm text-gray-400 dark:text-gray-500">Select an agreement from the list to view details</p>
          </div>
        )}
      </div>
    </div>
  );
}

/* ============================================================
   APP  (previously src/App.jsx)
   ============================================================ */

function App() {
  const [darkMode, setDarkMode] = useState(() => localStorage.getItem('lag_dark') === 'true');
  // Embedded = opened as a popup from the Loans tab, not standalone. A
  // real popup, not an iframe — Apps Script's /exec URL can't be framed,
  // so window.opener is the reliable signal here.
  const [embedded] = useState(() => !!window.opener);
  const [showHome, setShowHome] = useState(false);
  const [activeTab, setActiveTab] = useState('form');
  const [generatedAgreement, setGeneratedAgreement] = useState(null);
  const [toast, setToast] = useState(null);
  const [editData, setEditData] = useState(null);

  useEffect(() => {
    document.documentElement.classList.toggle('dark', darkMode);
    localStorage.setItem('lag_dark', darkMode);
  }, [darkMode]);

  // Accepts a prefill payload from the Admin Dashboard parent — same
  // channel "Edit & Re-generate" already uses, fed from outside instead
  // of localStorage. Ignores anything not matching the expected shape.
  useEffect(() => {
    if (!embedded) return;
    // The handler previously accepted a prefill from ANY origin, and the ready
    // ping was broadcast with '*'. Both are now restricted to Google's Apps
    // Script origins, which is where the parent dashboard is served from.
    const TRUSTED_ORIGINS = [
      'https://script.google.com',
      'https://script.googleusercontent.com',
      window.location.origin
    ];
    const isTrusted = (origin) =>
      TRUSTED_ORIGINS.indexOf(origin) !== -1 || /\.googleusercontent\.com$/.test(origin || '');

    const handler = (event) => {
      if (!isTrusted(event.origin)) return;
      const msg = event.data;
      if (!msg || msg.type !== 'stackupnest:prefill' || typeof msg.data !== 'object') return;
      setEditData(msg.data);
      setActiveTab('form');
      setGeneratedAgreement(null);
    };
    window.addEventListener('message', handler);
    // Let the parent know the generator is ready to receive a prefill —
    // the parent may have sent it before this listener was attached.
    try { window.opener.postMessage({ type: 'stackupnest:ready' }, 'https://script.google.com'); } catch (e) {}
    try { window.opener.postMessage({ type: 'stackupnest:ready' }, window.location.origin); } catch (e) {}
    return () => window.removeEventListener('message', handler);
  }, [embedded]);

  const showToast = (message, type = 'success') => {
    setToast({ message, type, id: Date.now() });
    setTimeout(() => setToast(null), 3500);
  };

  const handleGenerated = (agreement) => {
    setGeneratedAgreement(agreement);
    showToast('Agreement generated successfully!');
  };

  const handleEditAgreement = (data) => {
    setEditData(data);
    setActiveTab('form');
    setGeneratedAgreement(null);
  };

  const handleGetStarted = () => setShowHome(false);

  if (showHome) {
    return (
      <div className={darkMode ? 'dark' : ''}>
        <HomePage onGetStarted={handleGetStarted} />
      </div>
    );
  }

  return (
    <div className={darkMode ? 'dark' : ''}>
      <div className="min-h-screen bg-gray-50 dark:bg-gray-950 transition-colors duration-200">
        {!embedded && (
        <header className="sticky top-0 z-50 bg-white dark:bg-gray-900 border-b border-gray-200 dark:border-gray-800 shadow-sm">
          <div className="max-w-7xl mx-auto px-4 h-14 flex items-center justify-between gap-4">
            <div className="flex items-center gap-3">
              <div className="w-8 h-8 rounded-lg bg-blue-600 flex items-center justify-center flex-shrink-0">
                <Icon name="description" size={16} className="text-white" />
              </div>
              <div className="hidden sm:block">
                <span className="font-bold text-gray-900 dark:text-white text-sm">Loan Agreement Generator</span>
                <span className="text-xs text-gray-400 dark:text-gray-500 block leading-none">StackUp Nest</span>
              </div>
            </div>

            <nav className="flex items-center gap-1 bg-gray-100 dark:bg-gray-800 rounded-lg p-1">
              <button
                onClick={() => setActiveTab('form')}
                className={`flex items-center gap-1.5 px-3 py-1.5 rounded-md text-xs font-semibold transition-all ${
                  activeTab === 'form'
                    ? 'bg-white dark:bg-gray-700 text-blue-600 dark:text-blue-400 shadow-sm'
                    : 'text-gray-500 dark:text-gray-400 hover:text-gray-700 dark:hover:text-gray-200'
                }`}
              >
                <Icon name="add_circle" size={14} />
                New Agreement
              </button>
              <button
                onClick={() => setActiveTab('history')}
                className={`flex items-center gap-1.5 px-3 py-1.5 rounded-md text-xs font-semibold transition-all ${
                  activeTab === 'history'
                    ? 'bg-white dark:bg-gray-700 text-blue-600 dark:text-blue-400 shadow-sm'
                    : 'text-gray-500 dark:text-gray-400 hover:text-gray-700 dark:hover:text-gray-200'
                }`}
              >
                <Icon name="history" size={14} />
                History
              </button>
            </nav>

            <button
              onClick={() => setDarkMode((d) => !d)}
              className="w-8 h-8 rounded-lg flex items-center justify-center text-gray-500 dark:text-gray-400 hover:bg-gray-100 dark:hover:bg-gray-800 transition-colors"
              title="Toggle dark mode"
            >
              <Icon name={darkMode ? 'light_mode' : 'dark_mode'} size={17} />
            </button>
          </div>
        </header>
        )}

        {embedded && (
          <div className="sticky top-0 z-50 bg-blue-600 text-white text-xs font-semibold px-4 py-2 flex items-center gap-2">
            <Icon name="link" size={14} />
            Embedded from StackUp Nest Admin Dashboard \u2014 loan details below were pre-filled for you
          </div>
        )}

        {/* Signed loan agreements are the binding contracts for this lending
            business, and they are persisted ONLY in this browser's localStorage:
            they are not stored on the server, not linked to the LOANS ledger
            (only a free-text "Agreement Ref" is), and not captured by
            "Export Full Backup". Clearing site data or switching device/browser
            loses them. Surfaced explicitly until server-side persistence lands. */}
        <div role="note" className="max-w-7xl mx-auto px-4 pt-4">
          <div className="flex items-start gap-2 rounded-lg border border-amber-300 bg-amber-50 px-3 py-2 text-xs font-medium text-amber-900 dark:border-amber-700/60 dark:bg-amber-950/40 dark:text-amber-200">
            <Icon name="warning" size={15} className="mt-0.5 flex-shrink-0" />
            <span>
              <strong>Agreements are saved in this browser only.</strong> They are not
              backed up to the server and are not included in the dashboard&rsquo;s full backup.
              Download each agreement (PDF or DOCX) and file it somewhere durable, and do not rely
              on the History tab as your record of contract.
            </span>
          </div>
        </div>

        <main className="max-w-7xl mx-auto px-4 py-6">
          {activeTab === 'form' ? (
            <div className="grid grid-cols-1 xl:grid-cols-2 gap-6">
              <LoanForm onGenerated={handleGenerated} showToast={showToast} initialData={editData} onEditConsumed={() => setEditData(null)} />
              <AgreementPreview agreement={generatedAgreement} showToast={showToast} embedded={embedded} />
            </div>
          ) : (
            <HistoryPanel showToast={showToast} onEdit={handleEditAgreement} />
          )}
        </main>

        {toast && <Toast key={toast.id} message={toast.message} type={toast.type} />}
      </div>
    </div>
  );
}

const root = ReactDOM.createRoot(document.getElementById('root'));
root.render(<App />);
</script>
</body>
</html>