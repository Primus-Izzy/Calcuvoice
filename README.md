# Calcuvoice

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy)

## 1. Summary

This Google Sheets add-on is designed for freelancers, consultants, and small businesses who need a simple way to track their time and generate invoices. The add-on connects to the user's Google Calendar, pulls in events based on specified keywords, calculates billable hours, and generates professional-looking invoices. The entire process is managed from within a Google Sheet, providing a seamless and efficient workflow.

## 2. Core Features

*   **Calendar Import:**
    *   Import Google Calendar events into a Google Sheet.
    *   Filter events by keywords (e.g., "Project A", "Client B").
    *   Automatically calculate the duration of each event.
*   **Timesheet Management:**
    *   Organize imported events into a clear and easy-to-read timesheet.
    *   Allow users to set hourly rates for different projects or clients.
    *   Calculate billable totals for each event and for the entire timesheet.
*   **Invoice Generation:**
    *   Generate professional invoices from the timesheet data using a Google Docs template.
    *   Allow users to customize the invoice template with their own branding.
    *   Generate a PDF of the invoice.
*   **Email Invoices:**
    *   Send the PDF invoice directly to the client from within Google Sheets.

## 3. Technical Stack

*   **Backend:** Google Apps Script, using the `Calendar` Advanced Service and the `Gmail` API.
*   **Frontend:** A sidebar built with HTML Service for configuring settings, importing events, and generating invoices.
*   **Templates:** Google Docs will be used for the invoice templates.
*   **Data Storage:** All data will be stored in the user's Google Sheet.

## 4. Implementation Roadmap

### Phase 1: Single-User (MVP)
*   Implement the core functionality for a single user.
*   Build the sidebar UI for importing calendar events and configuring settings.
*   Create a default invoice template in Google Docs.
*   Implement the logic for generating and emailing invoices.

### Phase 2: Multi-Calendar/Team
*   Add support for importing events from multiple calendars.
*   Allow for multiple team members to track their time on the same sheet.
*   Add a feature to generate a consolidated invoice for the entire team.

### Phase 3: Approvals
*   Add an approval workflow for timesheets. For example, a team member could submit their timesheet for approval by a manager.
*   Send email notifications for approval requests.

### Phase 4: Templates/Library
*   Create a library of pre-built invoice templates.
*   Allow users to save and share their own custom templates.

## 5. Market and Competition

*   **Target Audience:** Freelancers, consultants, and small businesses.
*   **Key Competitors:** There are many time tracking and invoicing tools available, but many are standalone applications that don't integrate directly with Google Sheets. Some popular tools include Harvest, Toggl, and FreshBooks.
*   **Competitive Advantage:**
    *   **Deep Integration with Google Workspace:** The entire workflow is contained within Google Sheets, Calendar, and Gmail.
    *   **Cost-Effective:** A free or low-cost alternative to paid invoicing software.
    *   **Simplicity:** Easy to set up and use, with no need to learn a new application.

## 6. Go-To-Market Strategy

*   **Positioning:** "The easiest way to turn your Google Calendar into billable hours."
*   **Distribution:** Publish on the Google Workspace Marketplace.
*   **Content:** Create tutorials and guides for freelancers and small businesses on how to streamline their billing process.

## 7. Technical Feasibility and Quotas

*   The application is technically feasible using Google Apps Script.
*   **Quotas to consider:**
    *   **Calendar API usage:** The number of calendar events that can be retrieved in a single day is limited.
    *   **Email quota:** The number of emails that can be sent per day is limited.
    *   **Script runtime:** The invoice generation process could be slow if there are many line items.