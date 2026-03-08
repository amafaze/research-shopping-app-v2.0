# Research Shopping App (Flask) — Version 2.0

A simple research web app to study online shopping behavior under different weather mood conditions.

## Pages / Routes

### Main participant flow
- Start page (participant info):  
  `http://127.0.0.1:5000/page1`
- Shopping task:  
  `http://127.0.0.1:5000/page3`
- Thank you page (after checkout):  
  `http://127.0.0.1:5000/thank-you`
- Start a new response (resets session/cart):  
  `http://127.0.0.1:5000/new`

### Admin (data management)
- Admin login:  
  `http://127.0.0.1:5000/admin/login`
- Admin data management page (after login):  
  `http://127.0.0.1:5000/admin/data`
- Export Excel directly (after login):  
  `http://127.0.0.1:5000/admin/export/excel`

## Features

- **Page 1 (Start):** collects:
  - Full Name
  - ID Number
  - Weather Condition (Spring / Snow / Rain / Summer)
- **Page 3 (Shopping):**
  - 30 top-wear products (with images)
  - cart add/remove
  - fixed credit $500
  - weather mood background (YouTube video)
  - “Enable Weather Sound” button (browser requires click)
  - “Check Out & Complete” saves data and finishes
- **Thank You page:** confirmation + Start New Response button
- **Admin Data Management:**
  - Export Excel
  - Delete participant by Participant Code or ID number
  - Delete records by date range
  - Full reset (requires typing DELETE ALL)

## Install & Run (Local)

```bash
pip install -r requirements.txt
python app.py