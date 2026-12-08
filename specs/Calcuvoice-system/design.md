# Calcuvoice - Technical Design Specification

## System Architecture

### Overview
Calcuvoice follows a client-server architecture built on Google Apps Script and Google Sheets, providing a comprehensive invoicing solution with automated calculations, template management, and client communication capabilities.

### Core Components

#### 1. Invoice Engine Core
```javascript
class InvoiceEngine {
  // Core invoice processing and calculation logic
  - calculateLineItems()
  - applyTaxes()
  - processDiscounts()
  - generateTotals()
  - validateInvoice()
}
```

#### 2. Template Management System
```javascript
class TemplateManager {
  // Invoice template creation and management
  - createTemplate()
  - customizeTemplate()
  - validateTemplate()
  - exportTemplate()
  - importTemplate()
}
```

#### 3. Client Management System
```javascript
class ClientManager {
  // Client data and relationship management
  - addClient()
  - updateClientInfo()
  - getClientHistory()
  - managePaymentTerms()
  - trackClientPreferences()
}
```

#### 4. Product Catalog System
```javascript
class ProductCatalog {
  // Product and service management
  - addProduct()
  - updatePricing()
  - categorizeProducts()
  - manageInventory()
  - trackProductPerformance()
}
```

#### 5. Payment Tracking System
```javascript
class PaymentTracker {
  // Payment status and history management
  - recordPayment()
  - trackStatus()
  - calculateAging()
  - generateReminders()
  - processRecurring()
}
```

## Data Models

### Invoice Data Model
```javascript
const InvoiceSchema = {
  invoiceId: String,
  invoiceNumber: String,
  clientId: String,
  issueDate: Date,
  dueDate: Date,
  status: Enum['draft', 'sent', 'paid', 'overdue', 'cancelled'],
  lineItems: [{
    productId: String,
    description: String,
    quantity: Number,
    unitPrice: Number,
    taxRate: Number,
    discount: Number,
    total: Number
  }],
  subtotal: Number,
  taxAmount: Number,
  discountAmount: Number,
  totalAmount: Number,
  currency: String,
  paymentTerms: String,
  notes: String,
  template: String,
  recurring: {
    isRecurring: Boolean,
    frequency: String,
    endDate: Date,
    nextInvoiceDate: Date
  }
}
```

### Client Data Model
```javascript
const ClientSchema = {
  clientId: String,
  companyName: String,
  contactPerson: String,
  email: String,
  phone: String,
  address: {
    street: String,
    city: String,
    state: String,
    postalCode: String,
    country: String
  },
  taxId: String,
  paymentTerms: String,
  preferredCurrency: String,
  creditLimit: Number,
  accountBalance: Number,
  createdDate: Date,
  lastInvoiceDate: Date,
  totalInvoiced: Number,
  notes: String
}
```

### Product Data Model
```javascript
const ProductSchema = {
  productId: String,
  name: String,
  description: String,
  category: String,
  unitPrice: Number,
  currency: String,
  taxRate: Number,
  isActive: Boolean,
  createdDate: Date,
  lastModified: Date,
  salesCount: Number,
  totalRevenue: Number
}
```

## Technical Implementation

### Google Apps Script Architecture

#### Main Script (Code.gs)
```javascript
// Main entry point and global functions
function onInstall() {
  initializeSystem();
  createMenus();
  setupTriggers();
}

function onOpen() {
  createCustomMenus();
  checkPermissions();
}

// Global event handlers
function onEdit(e) {
  handleSheetChanges(e);
  updateCalculations(e);
}
```

#### Invoice Processing (InvoiceProcessor.gs)
```javascript
class InvoiceProcessor {
  constructor() {
    this.sheet = SpreadsheetApp.getActiveSpreadsheet();
    this.calculator = new CalculationEngine();
    this.validator = new InvoiceValidator();
  }
  
  createInvoice(invoiceData) {
    // Invoice creation logic
    const validatedData = this.validator.validate(invoiceData);
    const calculations = this.calculator.calculate(validatedData);
    const invoiceId = this.generateInvoiceId();
    
    return this.saveInvoice(invoiceId, validatedData, calculations);
  }
  
  updateInvoice(invoiceId, updates) {
    // Invoice update logic
    const currentInvoice = this.getInvoice(invoiceId);
    const mergedData = {...currentInvoice, ...updates};
    const recalculated = this.calculator.calculate(mergedData);
    
    return this.saveInvoice(invoiceId, mergedData, recalculated);
  }
}
```

#### Calculation Engine (CalculationEngine.gs)
```javascript
class CalculationEngine {
  calculateLineItem(item) {
    const baseAmount = item.quantity * item.unitPrice;
    const discountAmount = this.calculateDiscount(baseAmount, item.discount);
    const taxableAmount = baseAmount - discountAmount;
    const taxAmount = this.calculateTax(taxableAmount, item.taxRate);
    
    return {
      baseAmount,
      discountAmount,
      taxAmount,
      totalAmount: taxableAmount + taxAmount
    };
  }
  
  calculateInvoiceTotal(lineItems) {
    return lineItems.reduce((total, item) => {
      const itemCalculation = this.calculateLineItem(item);
      return {
        subtotal: total.subtotal + itemCalculation.baseAmount,
        totalDiscount: total.totalDiscount + itemCalculation.discountAmount,
        totalTax: total.totalTax + itemCalculation.taxAmount,
        grandTotal: total.grandTotal + itemCalculation.totalAmount
      };
    }, {subtotal: 0, totalDiscount: 0, totalTax: 0, grandTotal: 0});
  }
  
  calculateTax(amount, rate) {
    return amount * (rate / 100);
  }
  
  calculateDiscount(amount, discount) {
    if (discount.type === 'percentage') {
      return amount * (discount.value / 100);
    } else {
      return Math.min(discount.value, amount);
    }
  }
}
```

#### Template Engine (TemplateEngine.gs)
```javascript
class TemplateEngine {
  constructor() {
    this.templateSheet = this.getTemplateSheet();
    this.renderer = new TemplateRenderer();
  }
  
  applyTemplate(templateName, invoiceData) {
    const template = this.loadTemplate(templateName);
    const renderedInvoice = this.renderer.render(template, invoiceData);
    
    return this.createInvoiceSheet(renderedInvoice);
  }
  
  createCustomTemplate(templateData) {
    const validatedTemplate = this.validateTemplate(templateData);
    const templateId = this.generateTemplateId();
    
    return this.saveTemplate(templateId, validatedTemplate);
  }
  
  loadTemplate(templateName) {
    const templates = this.getAllTemplates();
    return templates.find(t => t.name === templateName);
  }
}
```

### Sheet Structure

#### Main Dashboard Sheet
- Invoice summary with status indicators
- Quick action buttons (Create, Send, Track)
- Recent activity feed
- Key metrics dashboard (monthly revenue, outstanding amounts)

#### Invoice Data Sheet
- Comprehensive invoice records
- Calculated fields for totals and aging
- Status tracking columns
- Payment history references

#### Client Management Sheet
- Client contact information
- Payment terms and preferences
- Invoice history summary
- Communication log

#### Product Catalog Sheet
- Product/service definitions
- Pricing and tax information
- Category classifications
- Performance metrics

#### Templates Sheet
- Template definitions and layouts
- Customization parameters
- Version control information
- Usage statistics

### Integration Points

#### Email Integration
```javascript
class EmailService {
  sendInvoice(invoiceId, clientEmail) {
    const invoice = this.getInvoiceData(invoiceId);
    const pdfBlob = this.generateInvoicePDF(invoice);
    const emailTemplate = this.getEmailTemplate(invoice.template);
    
    MailApp.sendEmail({
      to: clientEmail,
      subject: emailTemplate.subject,
      htmlBody: emailTemplate.body,
      attachments: [pdfBlob]
    });
    
    this.logEmailActivity(invoiceId, 'sent');
  }
  
  sendPaymentReminder(invoiceId) {
    const invoice = this.getInvoiceData(invoiceId);
    const reminderTemplate = this.getReminderTemplate(invoice.daysPastDue);
    
    // Send reminder email logic
    this.scheduleNextReminder(invoiceId);
  }
}
```

#### Payment Gateway Integration
```javascript
class PaymentGateway {
  generatePaymentLink(invoiceId) {
    const invoice = this.getInvoiceData(invoiceId);
    const paymentRequest = this.createPaymentRequest(invoice);
    
    return this.gateway.createPaymentLink(paymentRequest);
  }
  
  processPaymentNotification(webhookData) {
    const invoiceId = webhookData.invoiceId;
    const paymentAmount = webhookData.amount;
    
    this.recordPayment(invoiceId, paymentAmount, 'online');
    this.updateInvoiceStatus(invoiceId, 'paid');
    this.sendPaymentConfirmation(invoiceId);
  }
}
```

### Security Implementation

#### Data Protection
```javascript
class SecurityManager {
  encryptSensitiveData(data) {
    return CryptoJS.AES.encrypt(data, this.getEncryptionKey()).toString();
  }
  
  validateAccess(userId, operation) {
    const userRole = this.getUserRole(userId);
    const permissions = this.getRolePermissions(userRole);
    
    return permissions.includes(operation);
  }
  
  auditLog(userId, operation, details) {
    const auditEntry = {
      timestamp: new Date(),
      userId: userId,
      operation: operation,
      details: details,
      ipAddress: this.getClientIP()
    };
    
    this.writeAuditLog(auditEntry);
  }
}
```

### Error Handling

#### Validation Framework
```javascript
class InvoiceValidator {
  validate(invoiceData) {
    const errors = [];
    
    // Required field validation
    if (!invoiceData.clientId) {
      errors.push('Client is required');
    }
    
    // Line item validation
    invoiceData.lineItems.forEach((item, index) => {
      if (item.quantity <= 0) {
        errors.push(`Invalid quantity in line item ${index + 1}`);
      }
      if (item.unitPrice < 0) {
        errors.push(`Invalid price in line item ${index + 1}`);
      }
    });
    
    // Business rule validation
    if (this.isDuplicateInvoiceNumber(invoiceData.invoiceNumber)) {
      errors.push('Invoice number already exists');
    }
    
    if (errors.length > 0) {
      throw new ValidationError(errors);
    }
    
    return invoiceData;
  }
}
```

### Performance Optimization

#### Caching Strategy
```javascript
class CacheManager {
  constructor() {
    this.cache = CacheService.getScriptCache();
    this.CACHE_DURATION = 3600; // 1 hour
  }
  
  getClientData(clientId) {
    const cacheKey = `client_${clientId}`;
    let clientData = this.cache.get(cacheKey);
    
    if (!clientData) {
      clientData = this.loadClientFromSheet(clientId);
      this.cache.put(cacheKey, JSON.stringify(clientData), this.CACHE_DURATION);
    } else {
      clientData = JSON.parse(clientData);
    }
    
    return clientData;
  }
  
  invalidateCache(pattern) {
    // Implement cache invalidation logic
    this.cache.removeAll([pattern]);
  }
}
```

## Deployment Strategy

### Installation Process
1. Google Apps Script project setup
2. Required permissions configuration
3. Initial sheet template creation
4. Default data population
5. Menu and trigger installation
6. User onboarding and training

### Update Management
- Version control for script updates
- Data migration scripts for schema changes
- Backward compatibility maintenance
- Feature flag system for gradual rollouts

### Monitoring and Maintenance
- Error logging and reporting
- Performance metrics collection
- User activity analytics
- Automated backup procedures