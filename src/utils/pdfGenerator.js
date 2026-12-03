import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';

const formatCurrency = (val) =>
  `Rs. ${Number(val || 0).toLocaleString('en-IN', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  })}`;

const formatNum = (val) =>
  Number(val || 0).toLocaleString('en-IN', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });

/**
 * Standardized Monthly Attendance Register PDF
 * Format: A4 Landscape (841.89 pt x 595.28 pt)
 * Clean Monochrome / Neutral Slate Corporate Layout
 */
export function generateMonthlyAttendancePDF(employee, records, summary, monthYear) {
  try {
    const doc = new jsPDF({
      orientation: 'landscape',
      unit: 'pt',
      format: 'a4',
    });

    const pageWidth = doc.internal.pageSize.getWidth();
    const margin = 32;
    const contentWidth = pageWidth - margin * 2;

    // --- 1. DOCUMENT HEADER ---
    doc.setFillColor(15, 23, 42); // Slate 900 hairline
    doc.rect(margin, 20, contentWidth, 2, 'F');

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(13);
    doc.setTextColor(15, 23, 42);
    doc.text('GUPTHA OFFSET PRINTERS', margin, 38);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8);
    doc.setTextColor(71, 85, 105);
    doc.text('Visveshwara Nagar, Vidyaranyapura, Mysuru, Karnataka 570008 | Tel: 0821 248 2023', margin, 50);

    const printDate = new Date().toLocaleDateString('en-IN', {
      day: '2-digit',
      month: 'short',
      year: 'numeric',
    });

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(11);
    doc.setTextColor(15, 23, 42);
    doc.text('MONTHLY ATTENDANCE REGISTER', pageWidth - margin, 37, { align: 'right' });

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8);
    doc.setTextColor(71, 85, 105);
    doc.text(`Period: ${monthYear}   |   Generated: ${printDate}`, pageWidth - margin, 50, { align: 'right' });

    // --- 2. EMPLOYEE DETAILS GRID (4 Equal Columns) ---
    autoTable(doc, {
      startY: 58,
      margin: { left: margin, right: margin },
      body: [
        [
          { content: 'Employee Name:', styles: { fontStyle: 'bold', textColor: [51, 65, 85], fillColor: [248, 250, 252] } },
          { content: employee.name || '-', styles: { textColor: [15, 23, 42] } },
          { content: 'Employee Code:', styles: { fontStyle: 'bold', textColor: [51, 65, 85], fillColor: [248, 250, 252] } },
          { content: employee.emp_code || '-', styles: { textColor: [15, 23, 42] } },
          { content: 'Department:', styles: { fontStyle: 'bold', textColor: [51, 65, 85], fillColor: [248, 250, 252] } },
          { content: employee.department || '-', styles: { textColor: [15, 23, 42] } },
          { content: 'CL Balance:', styles: { fontStyle: 'bold', textColor: [51, 65, 85], fillColor: [248, 250, 252] } },
          { content: `${employee.cl_balance ?? 0} Days (1/Mo)`, styles: { textColor: [15, 23, 42] } },
        ],
        [
          { content: 'Designation:', styles: { fontStyle: 'bold', textColor: [51, 65, 85], fillColor: [248, 250, 252] } },
          { content: employee.designation || '-', styles: { textColor: [15, 23, 42] } },
          { content: 'Base Salary:', styles: { fontStyle: 'bold', textColor: [51, 65, 85], fillColor: [248, 250, 252] } },
          { content: `Rs. ${Number(employee.base_salary || 0).toLocaleString('en-IN')}`, styles: { textColor: [15, 23, 42] } },
          { content: 'Shift Timing:', styles: { fontStyle: 'bold', textColor: [51, 65, 85], fillColor: [248, 250, 252] } },
          { content: '09:00 AM - 07:00 PM', styles: { textColor: [15, 23, 42] } },
          { content: 'Lunch Break:', styles: { fontStyle: 'bold', textColor: [51, 65, 85], fillColor: [248, 250, 252] } },
          { content: '30 Minutes', styles: { textColor: [15, 23, 42] } },
        ],
      ],
      theme: 'grid',
      styles: {
        font: 'helvetica',
        fontSize: 7.5,
        cellPadding: { top: 4, right: 6, bottom: 4, left: 6 },
        lineColor: [203, 213, 225],
        lineWidth: 0.6,
        valign: 'middle',
      },
      columnStyles: {
        0: { cellWidth: 74 },
        1: { cellWidth: 120 },
        2: { cellWidth: 72 },
        3: { cellWidth: 112 },
        4: { cellWidth: 64 },
        5: { cellWidth: 140 },
        6: { cellWidth: 64 },
        7: { cellWidth: contentWidth - 646 },
      },
    });

    // --- 3. DAILY ATTENDANCE REGISTER TABLE ---
    const tableStartY = (doc.lastAutoTable ? doc.lastAutoTable.finalY : 100) + 8;

    const tableData = (records || []).map((r) => {
      const dayShort = (r.day_name || '').substring(0, 3);
      const formattedDate = (r.date || '').split('-').reverse().join('-');

      let inDisplay = r.in_time || '-';
      if (r.status === 'Holiday') inDisplay = r.remarks || 'Holiday';
      else if (r.status === 'Sunday') inDisplay = 'Weekly Off';
      else if (r.status === 'Leave') inDisplay = 'Leave';

      const otStr =
        r.ot_hours > 0
          ? `+${Math.floor(r.ot_hours)}:${Math.round((r.ot_hours % 1) * 60)
              .toString()
              .padStart(2, '0')}`
          : '-';

      const lessStr =
        r.less_duty_hours > 0
          ? `-${Math.floor(r.less_duty_hours)}:${Math.round((r.less_duty_hours % 1) * 60)
              .toString()
              .padStart(2, '0')}`
          : '-';

      return [
        dayShort,
        formattedDate,
        inDisplay,
        r.lunch_out || '-',
        r.lunch_in || '-',
        r.out_time || '-',
        r.lunch_duration_mins ? `${r.lunch_duration_mins}m` : '-',
        r.normal_duty_hrs ? `${r.normal_duty_hrs}:00` : '-',
        otStr,
        lessStr,
        r.status || 'Present',
        r.remarks || '-',
      ];
    });

    autoTable(doc, {
      startY: tableStartY,
      margin: { left: margin, right: margin },
      head: [[
        'Day',
        'Date',
        'In Time',
        'Lunch Out',
        'Lunch In',
        'Out Time',
        'Lunch',
        'Normal Hrs',
        'OT Hrs',
        'Less Duty',
        'Status',
        'Remarks',
      ]],
      body: tableData,
      theme: 'grid',
      styles: {
        font: 'helvetica',
        fontSize: 7.2,
        cellPadding: { top: 2.6, right: 4, bottom: 2.6, left: 4 },
        valign: 'middle',
        textColor: [30, 41, 59],
        lineColor: [203, 213, 225],
        lineWidth: 0.5,
      },
      headStyles: {
        fillColor: [241, 245, 249],
        textColor: [15, 23, 42],
        fontStyle: 'bold',
        halign: 'center',
        fontSize: 7.2,
        cellPadding: { top: 4, right: 4, bottom: 4, left: 4 },
        lineWidth: 0.6,
        lineColor: [148, 163, 184],
      },
      columnStyles: {
        0: { halign: 'center', cellWidth: 34 },
        1: { halign: 'center', cellWidth: 56 },
        2: { halign: 'center', cellWidth: 72 },
        3: { halign: 'center', cellWidth: 58 },
        4: { halign: 'center', cellWidth: 58 },
        5: { halign: 'center', cellWidth: 58 },
        6: { halign: 'center', cellWidth: 42 },
        7: { halign: 'center', cellWidth: 52 },
        8: { halign: 'center', cellWidth: 48 },
        9: { halign: 'center', cellWidth: 50 },
        10: { halign: 'center', cellWidth: 54 },
        11: { halign: 'left', cellWidth: contentWidth - 582 },
      },
      didParseCell: function (data) {
        if (data.section === 'body') {
          const status = data.row.raw[10];
          if (status === 'Sunday' || status === 'Holiday') {
            data.cell.styles.fillColor = [248, 250, 252];
            data.cell.styles.textColor = [71, 85, 105];
          } else if (status === 'Leave' || status === 'Absent') {
            data.cell.styles.fillColor = [241, 245, 249];
            if (data.column.index === 10) {
              data.cell.styles.fontStyle = 'bold';
            }
          }
        }
      },
    });

    // --- 4. CLEAN SUMMARY FOOTER TABLE ---
    const summaryStartY = (doc.lastAutoTable ? doc.lastAutoTable.finalY : 490) + 8;

    autoTable(doc, {
      startY: summaryStartY,
      margin: { left: margin, right: margin },
      head: [[
        'Total Days',
        'Present Days',
        'Holidays',
        'Approved Leaves',
        'Absent Days',
        'Total OT Hours',
        'Less Duty Hours',
        'Net Balance OT',
      ]],
      body: [[
        `${summary?.total_records || records.length}`,
        `${summary?.present_days || 0}`,
        `${summary?.holiday_days || 0}`,
        `${summary?.leave_days || 0}`,
        `${summary?.absent_days || 0}`,
        `${summary?.total_ot_hours || '0.00'} Hrs`,
        `${summary?.total_less_duty_hours || '0.00'} Hrs`,
        `${summary?.balance_ot_hours || '0.00'} Hrs`,
      ]],
      theme: 'grid',
      styles: {
        font: 'helvetica',
        fontSize: 8,
        halign: 'center',
        valign: 'middle',
        cellPadding: { top: 4.5, right: 6, bottom: 4.5, left: 6 },
        lineColor: [148, 163, 184],
        lineWidth: 0.6,
        textColor: [15, 23, 42],
        fontStyle: 'bold',
      },
      headStyles: {
        fillColor: [241, 245, 249],
        textColor: [51, 65, 85],
        fontSize: 7,
        fontStyle: 'bold',
        cellPadding: { top: 3.5, right: 6, bottom: 3.5, left: 6 },
      },
    });

    const filename = `${employee.emp_code || 'EMP'}_${monthYear}_Attendance_Register.pdf`;
    doc.save(filename);
    return true;
  } catch (err) {
    console.error('Error in generateMonthlyAttendancePDF:', err);
    alert('Failed to generate Attendance PDF: ' + err.message);
    return false;
  }
}

/**
 * Standardized Official Salary Slip PDF
 * Format: A4 Portrait (595.28 pt x 841.89 pt)
 * Clean Monochrome / Neutral Slate Corporate Layout
 */
export function generateSalarySlipPDF(employee, payrollData, monthYear) {
  try {
    const doc = new jsPDF({
      orientation: 'portrait',
      unit: 'pt',
      format: 'a4',
    });

    const pageWidth = doc.internal.pageSize.getWidth();
    const margin = 40;
    const contentWidth = pageWidth - margin * 2;

    // --- 1. DOCUMENT HEADER ---
    doc.setFillColor(15, 23, 42); // Slate 900 top hairline
    doc.rect(margin, 28, contentWidth, 2.5, 'F');

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(15);
    doc.setTextColor(15, 23, 42);
    doc.text('GUPTHA OFFSET PRINTERS', margin, 48);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8.5);
    doc.setTextColor(71, 85, 105);
    doc.text('Visveshwara Nagar, Vidyaranyapura, Mysuru, Karnataka 570008', margin, 62);
    doc.text('Tel: 0821 248 2023', margin, 74);

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(11);
    doc.setTextColor(15, 23, 42);
    doc.text('SALARY PAYSLIP', pageWidth - margin, 48, { align: 'right' });

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(9.5);
    doc.setTextColor(51, 65, 85);
    doc.text(`Period: ${monthYear}`, pageWidth - margin, 63, { align: 'right' });

    const generatedOn = new Date().toLocaleDateString('en-IN', {
      day: '2-digit',
      month: 'short',
      year: 'numeric',
    });
    doc.setFontSize(8);
    doc.setTextColor(100, 116, 139);
    doc.text(`Issued: ${generatedOn}`, pageWidth - margin, 75, { align: 'right' });

    doc.setDrawColor(148, 163, 184);
    doc.setLineWidth(0.75);
    doc.line(margin, 86, pageWidth - margin, 86);

    // --- 2. EMPLOYEE & ATTENDANCE SUMMARY GRID ---
    const b = payrollData.breakdown || {};
    const s = payrollData.stats || {};

    autoTable(doc, {
      startY: 98,
      margin: { left: margin, right: margin },
      body: [
        [
          { content: 'Employee Name', styles: { fontStyle: 'bold', fillColor: [248, 250, 252], textColor: [51, 65, 85] } },
          { content: employee.name || '-', styles: { textColor: [15, 23, 42] } },
          { content: 'Employee Code', styles: { fontStyle: 'bold', fillColor: [248, 250, 252], textColor: [51, 65, 85] } },
          { content: employee.emp_code || '-', styles: { textColor: [15, 23, 42] } },
        ],
        [
          { content: 'Department', styles: { fontStyle: 'bold', fillColor: [248, 250, 252], textColor: [51, 65, 85] } },
          { content: employee.department || '-', styles: { textColor: [15, 23, 42] } },
          { content: 'Designation', styles: { fontStyle: 'bold', fillColor: [248, 250, 252], textColor: [51, 65, 85] } },
          { content: employee.designation || '-', styles: { textColor: [15, 23, 42] } },
        ],
        [
          { content: 'Days in Month', styles: { fontStyle: 'bold', fillColor: [248, 250, 252], textColor: [51, 65, 85] } },
          { content: `${payrollData.daysInMonth || 31} Days (Present: ${s.presentDays || 0})`, styles: { textColor: [15, 23, 42] } },
          { content: 'OT / Less Duty', styles: { fontStyle: 'bold', fillColor: [248, 250, 252], textColor: [51, 65, 85] } },
          { content: `+${s.otHours || 0} hrs / -${s.lessDutyHours || 0} hrs`, styles: { textColor: [15, 23, 42] } },
        ],
      ],
      theme: 'grid',
      styles: {
        font: 'helvetica',
        fontSize: 8.5,
        cellPadding: { top: 6, right: 8, bottom: 6, left: 8 },
        lineColor: [203, 213, 225],
        lineWidth: 0.6,
        valign: 'middle',
      },
      columnStyles: {
        0: { cellWidth: contentWidth * 0.2 },
        1: { cellWidth: contentWidth * 0.3 },
        2: { cellWidth: contentWidth * 0.2 },
        3: { cellWidth: contentWidth * 0.3 },
      },
    });

    // --- 3. EARNINGS & DEDUCTIONS TABLE ---
    const baseSal = Number(b.baseSalary || 0);
    const otPay = Number(b.otAmount || 0);
    const otHours = Number(s.otHours || 0);
    const otRate = Number(b.otHourlyRate || (b.hourlyRate ? b.hourlyRate * 1.25 : 0));
    const grossEarn = Number(b.grossEarnings || baseSal + otPay);

    const pfDed = Number(b.pfDeduction || 0);
    const esiDed = Number(b.esiDeduction || 0);
    const loanDed = Number(b.loanAdvanceDeduction || 0);
    const lessDed = Number(b.lessDutyDeduction || 0);
    const lopDed = Number(b.lopDeduction || 0);
    const lopDays = Number(s.totalLOPDays || 0);
    const dailyRate = Number(b.dailyRate || baseSal / (payrollData.daysInMonth || 31));
    const totDed = Number(b.totalDeductions || pfDed + esiDed + loanDed + lessDed + lopDed);
    const netPay = Number(b.netPayable || grossEarn - totDed);

    const salaryTableData = [
      ['Fixed Base Salary', formatCurrency(baseSal), 'Provident Fund (PF 12%)', formatCurrency(pfDed)],
      [`Overtime Pay (${otHours} hrs @ ${formatNum(otRate)}/hr)`, formatCurrency(otPay), 'Employee State Insurance (ESI)', formatCurrency(esiDed)],
      ['Paid Casual Leave (1 Day Quota)', 'Included', 'Loan / Advance Recovery', formatCurrency(loanDed)],
      ['Holidays & Weekly Offs', 'Included', 'Less Duty Deduction', formatCurrency(lessDed)],
      ['', '', `Loss of Pay (${lopDays}d @ ${formatNum(dailyRate)}/d)`, formatCurrency(lopDed)],
      ['Gross Earnings', formatCurrency(grossEarn), 'Total Deductions', formatCurrency(totDed)],
    ];

    const tableStartY = (doc.lastAutoTable ? doc.lastAutoTable.finalY : 170) + 14;

    autoTable(doc, {
      startY: tableStartY,
      margin: { left: margin, right: margin },
      head: [['Earnings', 'Amount (INR)', 'Deductions', 'Amount (INR)']],
      body: salaryTableData,
      theme: 'grid',
      styles: {
        font: 'helvetica',
        fontSize: 8.5,
        cellPadding: { top: 7, right: 8, bottom: 7, left: 8 },
        textColor: [30, 41, 59],
        lineColor: [203, 213, 225],
        lineWidth: 0.6,
        valign: 'middle',
      },
      headStyles: {
        fillColor: [241, 245, 249],
        textColor: [15, 23, 42],
        fontStyle: 'bold',
        halign: 'left',
        lineWidth: 0.6,
        lineColor: [148, 163, 184],
        cellPadding: { top: 8, right: 8, bottom: 8, left: 8 },
      },
      columnStyles: {
        0: { cellWidth: contentWidth * 0.32, halign: 'left' },
        1: { cellWidth: contentWidth * 0.18, halign: 'right', fontStyle: 'bold' },
        2: { cellWidth: contentWidth * 0.32, halign: 'left' },
        3: { cellWidth: contentWidth * 0.18, halign: 'right', fontStyle: 'bold' },
      },
      didParseCell: function (data) {
        if (data.section === 'head' && (data.column.index === 1 || data.column.index === 3)) {
          data.cell.styles.halign = 'right';
        }
        if (data.section === 'body' && data.row.index === salaryTableData.length - 1) {
          data.cell.styles.fillColor = [241, 245, 249];
          data.cell.styles.textColor = [15, 23, 42];
          data.cell.styles.fontStyle = 'bold';
        }
      },
    });

    // --- 4. NET PAYABLE SUMMARY BOX ---
    const netPayY = (doc.lastAutoTable ? doc.lastAutoTable.finalY : 380) + 16;
    const netBoxHeight = 54;

    doc.setFillColor(248, 250, 252);
    doc.rect(margin, netPayY, contentWidth, netBoxHeight, 'F');
    doc.setDrawColor(51, 65, 85);
    doc.setLineWidth(1);
    doc.rect(margin, netPayY, contentWidth, netBoxHeight, 'S');

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8.5);
    doc.setTextColor(71, 85, 105);
    doc.text('NET SALARY PAYABLE', margin + 16, netPayY + 20);

    doc.setFontSize(16);
    doc.setTextColor(15, 23, 42);
    doc.text(formatCurrency(netPay), margin + 16, netPayY + 41);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8);
    doc.setTextColor(71, 85, 105);
    doc.text(
      `Gross (${formatCurrency(grossEarn)})  -  Deductions (${formatCurrency(totDed)})`,
      pageWidth - margin - 16,
      netPayY + 32,
      { align: 'right' }
    );

    // --- 5. SIGNATURES & FOOTER ---
    const signY = netPayY + netBoxHeight + 70;
    const lineLen = 140;
    const leftLineX = margin + 16;
    const rightLineX = pageWidth - margin - 16 - lineLen;

    doc.setDrawColor(148, 163, 184);
    doc.setLineWidth(0.75);
    doc.line(leftLineX, signY, leftLineX + lineLen, signY);
    doc.line(rightLineX, signY, rightLineX + lineLen, signY);

    doc.setFontSize(8.5);
    doc.setFont('helvetica', 'bold');
    doc.setTextColor(51, 65, 85);
    doc.text('Employee Signature', leftLineX + lineLen / 2, signY + 14, { align: 'center' });
    doc.text('Authorized Signatory', rightLineX + lineLen / 2, signY + 14, { align: 'center' });

    doc.setFontSize(7.5);
    doc.setFont('helvetica', 'normal');
    doc.setTextColor(100, 116, 139);
    doc.text('System-generated salary statement | Guptha Offset Printers HRMS', margin, signY + 42);

    const filename = `${employee.emp_code || 'EMP'}_${monthYear}_Salary_Slip.pdf`;
    doc.save(filename);
    return true;
  } catch (err) {
    console.error('Error in generateSalarySlipPDF:', err);
    return false;
  }
}
