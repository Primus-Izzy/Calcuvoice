/**
 * Calcuvoice - Time Tracking & Invoice Generation for Google Sheets
 * Turn your Google Calendar into billable hours and professional invoices
 */

/**
 * Creates the add-on menu when the spreadsheet opens
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Calcuvoice')
    .addItem('Open Time Tracker', 'showSidebar')
    .addSeparator()
    .addItem('Import Calendar Events', 'importCalendarEvents')
    .addItem('Generate Invoice', 'generateInvoice')
    .addSeparator()
    .addItem('Settings', 'showSettings')
    .addItem('About Calcuvoice', 'showAbout')
    .addToUi();
}

/**
 * Shows the main sidebar interface
 */
function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('Calcuvoice - Time Tracker')
    .setWidth(400);
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Shows information about the add-on
 */
function showAbout() {
  const ui = SpreadsheetApp.getUi();
  ui.alert('Calcuvoice',
    'Calcuvoice v1.0\n\n' +
    'Transform your Google Calendar into billable hours and professional invoices.\n\n' +
    'Features:\n' +
    '• Import calendar events by keywords\n' +
    '• Calculate billable hours automatically\n' +
    '• Generate professional invoices\n' +
    '• Email invoices directly to clients\n' +
    '• Track projects and rates\n\n' +
    'Author: Isreal Oyarinde',
    ui.ButtonSet.OK);
}

/**
 * Shows settings dialog
 */
function showSettings() {
  const html = HtmlService.createHtmlOutputFromFile('Settings')
    .setWidth(500)
    .setHeight(400);
  SpreadsheetApp.getUi().showModalDialog(html, 'Calcuvoice Settings');
}

/**
 * Gets user settings from PropertiesService
 */
function getSettings() {
  const properties = PropertiesService.getDocumentProperties();
  const settings = {
    defaultHourlyRate: parseFloat(properties.getProperty('CV_DEFAULT_RATE') || '50'),
    currency: properties.getProperty('CV_CURRENCY') || 'USD',
    invoicePrefix: properties.getProperty('CV_INVOICE_PREFIX') || 'INV',
    companyName: properties.getProperty('CV_COMPANY_NAME') || '',
    companyEmail: properties.getProperty('CV_COMPANY_EMAIL') || Session.getActiveUser().getEmail(),
    companyAddress: properties.getProperty('CV_COMPANY_ADDRESS') || '',
    calendarId: properties.getProperty('CV_CALENDAR_ID') || 'primary',
    keywords: JSON.parse(properties.getProperty('CV_KEYWORDS') || '[]'),
    invoiceTemplate: properties.getProperty('CV_INVOICE_TEMPLATE') || '',
    taxRate: parseFloat(properties.getProperty('CV_TAX_RATE') || '0'),
    lastInvoiceNumber: parseInt(properties.getProperty('CV_LAST_INVOICE_NUM') || '0')
  };
  
  return settings;
}

/**
 * Saves user settings to PropertiesService
 */
function saveSettings(settings) {
  try {
    const properties = PropertiesService.getDocumentProperties();
    
    properties.setProperties({
      'CV_DEFAULT_RATE': settings.defaultHourlyRate.toString(),
      'CV_CURRENCY': settings.currency,
      'CV_INVOICE_PREFIX': settings.invoicePrefix,
      'CV_COMPANY_NAME': settings.companyName,
      'CV_COMPANY_EMAIL': settings.companyEmail,
      'CV_COMPANY_ADDRESS': settings.companyAddress,
      'CV_CALENDAR_ID': settings.calendarId,
      'CV_KEYWORDS': JSON.stringify(settings.keywords),
      'CV_INVOICE_TEMPLATE': settings.invoiceTemplate || '',
      'CV_TAX_RATE': settings.taxRate.toString()
    });
    
    return { success: true };
  } catch (error) {
    console.error('Error saving settings:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Gets available calendars for the user
 */
function getAvailableCalendars() {
  try {
    const calendars = CalendarApp.getAllCalendars();
    return calendars.map(cal => ({
      id: cal.getId(),
      name: cal.getName(),
      isPrimary: cal.getId() === CalendarApp.getDefaultCalendar().getId()
    }));
  } catch (error) {
    console.error('Error getting calendars:', error);
    return [{ id: 'primary', name: 'Primary Calendar', isPrimary: true }];
  }
}

/**
 * Imports calendar events based on date range and keywords
 */
function importCalendarEvents(config = {}) {
  try {
    const settings = getSettings();
    const startDate = config.startDate ? new Date(config.startDate) : new Date(Date.now() - 7 * 24 * 60 * 60 * 1000);
    const endDate = config.endDate ? new Date(config.endDate) : new Date();
    const keywords = config.keywords || settings.keywords;
    const calendarId = config.calendarId || settings.calendarId;
    
    // Get calendar
    let calendar;
    if (calendarId === 'primary') {
      calendar = CalendarApp.getDefaultCalendar();
    } else {
      calendar = CalendarApp.getCalendarById(calendarId);
    }
    
    if (!calendar) {
      return { success: false, error: 'Calendar not found or not accessible.' };
    }
    
    // Get events
    const events = calendar.getEvents(startDate, endDate);
    
    // Filter events by keywords if specified
    let filteredEvents = events;
    if (keywords && keywords.length > 0) {
      filteredEvents = events.filter(event => {
        const title = event.getTitle().toLowerCase();
        const description = (event.getDescription() || '').toLowerCase();
        return keywords.some(keyword => 
          title.includes(keyword.toLowerCase()) || description.includes(keyword.toLowerCase())
        );
      });
    }
    
    // Process events into timesheet data
    const timesheetData = filteredEvents.map(event => {
      const startTime = event.getStartTime();
      const endTime = event.getEndTime();
      const duration = (endTime.getTime() - startTime.getTime()) / (1000 * 60 * 60); // Hours
      
      return {
        date: Utilities.formatDate(startTime, Session.getActiveUser().getTimeZone(), 'yyyy-MM-dd'),
        startTime: Utilities.formatDate(startTime, Session.getActiveUser().getTimeZone(), 'HH:mm'),
        endTime: Utilities.formatDate(endTime, Session.getActiveUser().getTimeZone(), 'HH:mm'),
        duration: Math.round(duration * 100) / 100, // Round to 2 decimal places
        project: event.getTitle(),
        description: event.getDescription() || '',
        rate: settings.defaultHourlyRate,
        billable: true,
        invoiced: false
      };
    });
    
    // Add to timesheet
    if (timesheetData.length > 0) {
      addToTimesheet(timesheetData);
    }
    
    return {
      success: true,
      eventsImported: timesheetData.length,
      totalHours: timesheetData.reduce((sum, item) => sum + item.duration, 0)
    };
    
  } catch (error) {
    console.error('Error importing calendar events:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Gets or creates the timesheet
 */
function getOrCreateTimesheetSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName('Timesheet');
  
  if (!sheet) {
    sheet = spreadsheet.insertSheet('Timesheet');
    
    // Set up headers
    const headers = [
      'Date', 'Start Time', 'End Time', 'Duration (hrs)', 'Project', 
      'Description', 'Rate ($/hr)', 'Amount', 'Billable', 'Invoiced', 'Invoice #'
    ];
    
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setValues([headers]);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#4285f4');
    headerRange.setFontColor('white');
    
    // Format columns
    sheet.getRange('A:A').setNumberFormat('yyyy-mm-dd'); // Date
    sheet.getRange('B:C').setNumberFormat('hh:mm'); // Time
    sheet.getRange('D:D').setNumberFormat('0.00'); // Duration
    sheet.getRange('G:H').setNumberFormat('$0.00'); // Rate and Amount
    sheet.getRange('I:J').setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList(['TRUE', 'FALSE'])
      .setAllowInvalid(false)
      .build()); // Billable and Invoiced
    
    // Set column widths
    sheet.setColumnWidth(1, 100); // Date
    sheet.setColumnWidth(2, 80);  // Start Time
    sheet.setColumnWidth(3, 80);  // End Time
    sheet.setColumnWidth(4, 100); // Duration
    sheet.setColumnWidth(5, 200); // Project
    sheet.setColumnWidth(6, 250); // Description
    sheet.setColumnWidth(7, 100); // Rate
    sheet.setColumnWidth(8, 100); // Amount
    sheet.setColumnWidth(9, 80);  // Billable
    sheet.setColumnWidth(10, 80); // Invoiced
    sheet.setColumnWidth(11, 100); // Invoice #
  }
  
  return sheet;
}

/**
 * Adds time entries to the timesheet
 */
function addToTimesheet(entries) {
  try {
    const sheet = getOrCreateTimesheetSheet();
    const lastRow = sheet.getLastRow();
    
    // Prepare data with calculated amounts
    const data = entries.map(entry => [
      entry.date,
      entry.startTime,
      entry.endTime,
      entry.duration,
      entry.project,
      entry.description,
      entry.rate,
      entry.duration * entry.rate, // Calculate amount
      entry.billable,
      entry.invoiced,
      entry.invoiceNumber || ''
    ]);
    
    // Insert data
    const range = sheet.getRange(lastRow + 1, 1, data.length, data[0].length);
    range.setValues(data);
    
    return { success: true, entriesAdded: entries.length };
  } catch (error) {
    console.error('Error adding to timesheet:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Gets timesheet data with optional filters
 */
function getTimesheetData(filters = {}) {
  try {
    const sheet = getOrCreateTimesheetSheet();
    const range = sheet.getDataRange();
    const values = range.getValues();
    
    if (values.length <= 1) {
      return { data: [], summary: {} };
    }
    
    const headers = values[0];
    const data = values.slice(1).map(row => {
      const entry = {};
      headers.forEach((header, index) => {
        entry[header] = row[index];
      });
      return entry;
    });
    
    // Apply filters
    let filteredData = data;
    
    if (filters.startDate) {
      const startDate = new Date(filters.startDate);
      filteredData = filteredData.filter(entry => new Date(entry.Date) >= startDate);
    }
    
    if (filters.endDate) {
      const endDate = new Date(filters.endDate);
      filteredData = filteredData.filter(entry => new Date(entry.Date) <= endDate);
    }
    
    if (filters.project) {
      filteredData = filteredData.filter(entry => 
        entry.Project.toLowerCase().includes(filters.project.toLowerCase())
      );
    }
    
    if (filters.billableOnly) {
      filteredData = filteredData.filter(entry => entry.Billable === true);
    }
    
    if (filters.uninvoicedOnly) {
      filteredData = filteredData.filter(entry => entry.Invoiced === false);
    }
    
    // Calculate summary
    const summary = {
      totalEntries: filteredData.length,
      totalHours: filteredData.reduce((sum, entry) => sum + (entry['Duration (hrs)'] || 0), 0),
      totalAmount: filteredData.reduce((sum, entry) => sum + (entry.Amount || 0), 0),
      billableHours: filteredData.filter(e => e.Billable).reduce((sum, entry) => sum + (entry['Duration (hrs)'] || 0), 0),
      billableAmount: filteredData.filter(e => e.Billable).reduce((sum, entry) => sum + (entry.Amount || 0), 0)
    };
    
    return { data: filteredData, summary: summary };
    
  } catch (error) {
    console.error('Error getting timesheet data:', error);
    return { data: [], summary: {}, error: error.toString() };
  }
}

/**
 * Gets project data for analytics
 */
function getProjectAnalytics(dateRange = {}) {
  try {
    const timesheetData = getTimesheetData(dateRange);
    const data = timesheetData.data;
    
    // Group by project
    const projectStats = {};
    
    data.forEach(entry => {
      const project = entry.Project || 'Unnamed Project';
      
      if (!projectStats[project]) {
        projectStats[project] = {
          totalHours: 0,
          totalAmount: 0,
          entries: 0,
          averageRate: 0
        };
      }
      
      projectStats[project].totalHours += entry['Duration (hrs)'] || 0;
      projectStats[project].totalAmount += entry.Amount || 0;
      projectStats[project].entries += 1;
    });
    
    // Calculate average rates
    Object.keys(projectStats).forEach(project => {
      const stats = projectStats[project];
      stats.averageRate = stats.totalHours > 0 ? stats.totalAmount / stats.totalHours : 0;
    });
    
    return projectStats;
  } catch (error) {
    console.error('Error getting project analytics:', error);
    return {};
  }
}

/**
 * Generates an invoice from timesheet data
 */
function generateInvoice(config) {
  try {
    const settings = getSettings();
    
    // Get timesheet data for invoice
    const filters = {
      startDate: config.startDate,
      endDate: config.endDate,
      project: config.project,
      billableOnly: true,
      uninvoicedOnly: config.uninvoicedOnly !== false
    };
    
    const timesheetData = getTimesheetData(filters);
    
    if (timesheetData.data.length === 0) {
      return { success: false, error: 'No billable, uninvoiced entries found for the specified criteria.' };
    }
    
    // Generate invoice number
    const invoiceNumber = getNextInvoiceNumber();
    
    // Create invoice document
    const invoiceDoc = createInvoiceDocument(config, timesheetData.data, invoiceNumber, settings);
    
    if (!invoiceDoc) {
      return { success: false, error: 'Failed to create invoice document.' };
    }
    
    // Mark entries as invoiced
    markEntriesAsInvoiced(timesheetData.data, invoiceNumber);
    
    // Generate PDF
    const pdfBlob = createInvoicePDF(invoiceDoc);
    
    // Save invoice record
    saveInvoiceRecord({
      invoiceNumber: invoiceNumber,
      clientName: config.clientName,
      clientEmail: config.clientEmail,
      totalAmount: timesheetData.summary.billableAmount,
      entries: timesheetData.data.length,
      dateGenerated: new Date().toISOString(),
      documentId: invoiceDoc.getId()
    });
    
    return {
      success: true,
      invoiceNumber: invoiceNumber,
      documentId: invoiceDoc.getId(),
      documentUrl: invoiceDoc.getUrl(),
      totalAmount: timesheetData.summary.billableAmount,
      entriesCount: timesheetData.data.length,
      pdfBlob: pdfBlob
    };
    
  } catch (error) {
    console.error('Error generating invoice:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Gets the next invoice number
 */
function getNextInvoiceNumber() {
  const properties = PropertiesService.getDocumentProperties();
  const settings = getSettings();
  const lastNumber = parseInt(properties.getProperty('CV_LAST_INVOICE_NUM') || '0');
  const nextNumber = lastNumber + 1;
  
  properties.setProperty('CV_LAST_INVOICE_NUM', nextNumber.toString());
  
  return settings.invoicePrefix + '-' + nextNumber.toString().padStart(4, '0');
}

/**
 * Creates the invoice Google Doc
 */
function createInvoiceDocument(config, entries, invoiceNumber, settings) {
  try {
    // Create new document
    const doc = DocumentApp.create(`Invoice ${invoiceNumber} - ${config.clientName}`);
    const body = doc.getBody();
    
    // Clear existing content
    body.clear();
    
    // Add invoice header
    const title = body.appendParagraph(`INVOICE ${invoiceNumber}`);
    title.setHeading(DocumentApp.ParagraphHeading.HEADING1);
    title.getChild(0).asText().setFontSize(24).setBold(true);
    
    body.appendParagraph(''); // Spacer
    
    // Company info
    if (settings.companyName) {
      body.appendParagraph(settings.companyName).getChild(0).asText().setBold(true).setFontSize(16);
    }
    if (settings.companyAddress) {
      body.appendParagraph(settings.companyAddress);
    }
    if (settings.companyEmail) {
      body.appendParagraph(settings.companyEmail);
    }
    
    body.appendParagraph(''); // Spacer
    
    // Invoice details
    const invoiceDate = Utilities.formatDate(new Date(), Session.getActiveUser().getTimeZone(), 'MMMM dd, yyyy');
    body.appendParagraph(`Invoice Date: ${invoiceDate}`);
    body.appendParagraph(`Due Date: ${config.dueDate || invoiceDate}`);
    
    body.appendParagraph(''); // Spacer
    
    // Client info
    body.appendParagraph('Bill To:').getChild(0).asText().setBold(true);
    body.appendParagraph(config.clientName);
    if (config.clientAddress) {
      body.appendParagraph(config.clientAddress);
    }
    if (config.clientEmail) {
      body.appendParagraph(config.clientEmail);
    }
    
    body.appendParagraph(''); // Spacer
    
    // Create table for line items
    const table = body.appendTable();
    
    // Header row
    const headerRow = table.appendTableRow();
    headerRow.appendTableCell('Date').getChild(0).asText().setBold(true);
    headerRow.appendTableCell('Project').getChild(0).asText().setBold(true);
    headerRow.appendTableCell('Description').getChild(0).asText().setBold(true);
    headerRow.appendTableCell('Hours').getChild(0).asText().setBold(true);
    headerRow.appendTableCell('Rate').getChild(0).asText().setBold(true);
    headerRow.appendTableCell('Amount').getChild(0).asText().setBold(true);
    
    // Data rows
    let totalAmount = 0;
    entries.forEach(entry => {
      const row = table.appendTableRow();
      row.appendTableCell(entry.Date);
      row.appendTableCell(entry.Project);
      row.appendTableCell(entry.Description || '');
      row.appendTableCell(entry['Duration (hrs)'].toString());
      row.appendTableCell(`${settings.currency} ${entry['Rate ($/hr)']}`);
      row.appendTableCell(`${settings.currency} ${entry.Amount.toFixed(2)}`);
      totalAmount += entry.Amount;
    });
    
    // Total row
    if (settings.taxRate > 0) {
      const subtotalRow = table.appendTableRow();
      subtotalRow.appendTableCell('').setWidth(100);
      subtotalRow.appendTableCell('').setWidth(150);
      subtotalRow.appendTableCell('').setWidth(200);
      subtotalRow.appendTableCell('').setWidth(80);
      subtotalRow.appendTableCell('Subtotal:').getChild(0).asText().setBold(true);
      subtotalRow.appendTableCell(`${settings.currency} ${totalAmount.toFixed(2)}`).getChild(0).asText().setBold(true);
      
      const taxAmount = totalAmount * (settings.taxRate / 100);
      const taxRow = table.appendTableRow();
      taxRow.appendTableCell('');
      taxRow.appendTableCell('');
      taxRow.appendTableCell('');
      taxRow.appendTableCell('');
      taxRow.appendTableCell(`Tax (${settings.taxRate}%):`).getChild(0).asText().setBold(true);
      taxRow.appendTableCell(`${settings.currency} ${taxAmount.toFixed(2)}`).getChild(0).asText().setBold(true);
      
      totalAmount += taxAmount;
    }
    
    const totalRow = table.appendTableRow();
    totalRow.appendTableCell('');
    totalRow.appendTableCell('');
    totalRow.appendTableCell('');
    totalRow.appendTableCell('');
    totalRow.appendTableCell('Total:').getChild(0).asText().setBold(true).setFontSize(14);
    totalRow.appendTableCell(`${settings.currency} ${totalAmount.toFixed(2)}`).getChild(0).asText().setBold(true).setFontSize(14);
    
    // Payment terms
    body.appendParagraph(''); // Spacer
    if (config.paymentTerms) {
      body.appendParagraph('Payment Terms:').getChild(0).asText().setBold(true);
      body.appendParagraph(config.paymentTerms);
    }
    
    // Notes
    if (config.notes) {
      body.appendParagraph(''); // Spacer
      body.appendParagraph('Notes:').getChild(0).asText().setBold(true);
      body.appendParagraph(config.notes);
    }
    
    return doc;
    
  } catch (error) {
    console.error('Error creating invoice document:', error);
    return null;
  }
}

/**
 * Creates a PDF from the invoice document
 */
function createInvoicePDF(doc) {
  try {
    const blob = doc.getAs(MimeType.PDF);
    blob.setName(`${doc.getName()}.pdf`);
    return blob;
  } catch (error) {
    console.error('Error creating PDF:', error);
    return null;
  }
}

/**
 * Marks timesheet entries as invoiced
 */
function markEntriesAsInvoiced(entries, invoiceNumber) {
  try {
    const sheet = getOrCreateTimesheetSheet();
    const range = sheet.getDataRange();
    const values = range.getValues();
    const headers = values[0];
    
    // Find column indices
    const dateCol = headers.indexOf('Date');
    const projectCol = headers.indexOf('Project');
    const invoicedCol = headers.indexOf('Invoiced');
    const invoiceNumCol = headers.indexOf('Invoice #');
    
    // Mark matching entries
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const matchingEntry = entries.find(entry => 
        entry.Date === row[dateCol] && entry.Project === row[projectCol]
      );
      
      if (matchingEntry) {
        sheet.getRange(i + 1, invoicedCol + 1).setValue(true);
        sheet.getRange(i + 1, invoiceNumCol + 1).setValue(invoiceNumber);
      }
    }
    
  } catch (error) {
    console.error('Error marking entries as invoiced:', error);
  }
}

/**
 * Saves invoice record
 */
function saveInvoiceRecord(invoice) {
  try {
    const sheet = getOrCreateInvoicesSheet();
    const lastRow = sheet.getLastRow();
    
    const data = [
      invoice.invoiceNumber,
      invoice.clientName,
      invoice.clientEmail,
      new Date(invoice.dateGenerated),
      invoice.totalAmount,
      invoice.entries,
      'Generated',
      invoice.documentId,
      '' // Payment Date - empty initially
    ];
    
    sheet.getRange(lastRow + 1, 1, 1, data.length).setValues([data]);
    
  } catch (error) {
    console.error('Error saving invoice record:', error);
  }
}

/**
 * Gets or creates the invoices tracking sheet
 */
function getOrCreateInvoicesSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName('Invoices');
  
  if (!sheet) {
    sheet = spreadsheet.insertSheet('Invoices');
    
    // Set up headers
    const headers = [
      'Invoice #', 'Client Name', 'Client Email', 'Date Generated', 
      'Total Amount', 'Line Items', 'Status', 'Document ID', 'Payment Date'
    ];
    
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setValues([headers]);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#34a853');
    headerRange.setFontColor('white');
    
    // Format columns
    sheet.getRange('D:D').setNumberFormat('yyyy-mm-dd'); // Date
    sheet.getRange('E:E').setNumberFormat('$0.00'); // Amount
    sheet.getRange('I:I').setNumberFormat('yyyy-mm-dd'); // Payment Date
    
    // Set column widths
    sheet.setColumnWidth(1, 120); // Invoice #
    sheet.setColumnWidth(2, 150); // Client Name
    sheet.setColumnWidth(3, 200); // Client Email
    sheet.setColumnWidth(4, 120); // Date Generated
    sheet.setColumnWidth(5, 100); // Total Amount
    sheet.setColumnWidth(6, 80);  // Line Items
    sheet.setColumnWidth(7, 100); // Status
    sheet.setColumnWidth(8, 200); // Document ID
    sheet.setColumnWidth(9, 120); // Payment Date
  }
  
  return sheet;
}

/**
 * Gets invoice records
 */
function getInvoiceRecords() {
  try {
    const sheet = getOrCreateInvoicesSheet();
    const range = sheet.getDataRange();
    const values = range.getValues();
    
    if (values.length <= 1) {
      return [];
    }
    
    const headers = values[0];
    return values.slice(1).map(row => {
      const record = {};
      headers.forEach((header, index) => {
        record[header] = row[index];
      });
      return record;
    });
    
  } catch (error) {
    console.error('Error getting invoice records:', error);
    return [];
  }
}

/**
 * Emails an invoice to a client
 */
function emailInvoice(invoiceNumber, recipientEmail, subject, message, pdfBlob) {
  try {
    if (!pdfBlob) {
      return { success: false, error: 'PDF attachment not available.' };
    }
    
    const fullSubject = subject || `Invoice ${invoiceNumber}`;
    const fullMessage = message || `Please find attached invoice ${invoiceNumber}.`;
    
    GmailApp.sendEmail(recipientEmail, fullSubject, fullMessage, {
      attachments: [pdfBlob]
    });
    
    // Update invoice status
    updateInvoiceStatus(invoiceNumber, 'Sent');
    
    return { success: true };
    
  } catch (error) {
    console.error('Error emailing invoice:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Updates invoice status
 */
function updateInvoiceStatus(invoiceNumber, status) {
  try {
    const sheet = getOrCreateInvoicesSheet();
    const range = sheet.getDataRange();
    const values = range.getValues();
    
    for (let i = 1; i < values.length; i++) {
      if (values[i][0] === invoiceNumber) {
        sheet.getRange(i + 1, 7).setValue(status); // Status column
        break;
      }
    }
    
  } catch (error) {
    console.error('Error updating invoice status:', error);
  }
}

/**
 * Deletes a timesheet entry
 */
function deleteTimesheetEntry(rowIndex) {
  try {
    const sheet = getOrCreateTimesheetSheet();
    sheet.deleteRow(rowIndex + 1); // +1 for header row
    return { success: true };
  } catch (error) {
    console.error('Error deleting timesheet entry:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Updates a timesheet entry
 */
function updateTimesheetEntry(rowIndex, updatedEntry) {
  try {
    const sheet = getOrCreateTimesheetSheet();
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    
    headers.forEach((header, colIndex) => {
      if (updatedEntry.hasOwnProperty(header)) {
        let value = updatedEntry[header];
        
        // Calculate amount if duration or rate changed
        if (header === 'Duration (hrs)' || header === 'Rate ($/hr)') {
          const duration = header === 'Duration (hrs)' ? value : sheet.getRange(rowIndex + 1, headers.indexOf('Duration (hrs)') + 1).getValue();
          const rate = header === 'Rate ($/hr)' ? value : sheet.getRange(rowIndex + 1, headers.indexOf('Rate ($/hr)') + 1).getValue();
          const amount = duration * rate;
          sheet.getRange(rowIndex + 1, headers.indexOf('Amount') + 1).setValue(amount);
        }
        
        sheet.getRange(rowIndex + 1, colIndex + 1).setValue(value);
      }
    });
    
    return { success: true };
  } catch (error) {
    console.error('Error updating timesheet entry:', error);
    return { success: false, error: error.toString() };
  }
}

/**
 * Include function for HTML templating
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}