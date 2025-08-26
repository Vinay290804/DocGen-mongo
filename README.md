
# **DocGen-Mongo**  
Automated Offer Letter & Certificate Generation System using **MongoDB**  

## **Overview**  
`DocGen-Mongo` is a system to automate the generation of **offer letters**, **appointment letters**, **experience letters**, and **certificates**. It uses **MongoDB** to store templates, audit logs, and generated document metadata. The system supports **single and bulk document generation**, **PDF export**, **preview**, and **audit tracking**.

---

## **Features**
✔ Template management in MongoDB with placeholders like `{{name}}`, `{{date}}`  
✔ Single & bulk generation from CSV/Excel with mapping to placeholders  
✔ Preview before download  
✔ Export documents as **PDF**  
✔ Audit trail in MongoDB (who generated what and when)  
✔ Role-based access (Admin / HR / Staff)  
✔ Optional **Email sending of generated documents**  

---

## **Technology Stack**
- **Backend:** Python (Flask)
- **Database:** MongoDB
- **Libraries:**  
  - `Flask` – for API and Web Interface  
  - `reportlab` – for PDF generation  
  - `pymongo` – MongoDB connection  
  - `pandas` – for bulk CSV processing  
  - `jinja2` – for template rendering  

---

## **Setup Instructions**

### **1. Clone the Repository**
```bash
git clone https://github.com/your-username/docgen-mongo.git
cd docgen-mongo
```

### **2. Create Virtual Environment**
```bash
python3 -m venv venv
source venv/bin/activate   # On Windows: venv\Scripts\activate
```

### **3. Install Dependencies**
```bash
pip install flask pymongo pandas reportlab jinja2
```

### **4. Start MongoDB**
Make sure **MongoDB** is running on `mongodb://localhost:27017`.

### **5. Seed Sample Templates**
Run this in MongoDB shell:
```javascript
use docgen
db.templates.insertMany([
  {
    "name": "offer_letter",
    "content": "Dear {{name}},\n\nWe are pleased to offer you the position of {{position}} starting on {{date}}.\n\nRegards,\nCompany HR"
  },
  {
    "name": "experience_letter",
    "content": "This is to certify that {{name}} has worked with us as a {{position}} from {{start_date}} to {{end_date}}.\n\nRegards,\nCompany HR"
  }
])
```

### **6. Run the Application**
```bash
python app.py
```

Server will run on: **http://127.0.0.1:5000**

---

## **API Endpoints**

### **1. Single Document Generation**
**POST** `/generate`  
Request Body:
```json
{
  "template_name": "offer_letter",
  "data": {
    "name": "John Doe",
    "position": "Software Engineer",
    "date": "2025-08-26"
  }
}
```
Response:
- Generates `output.pdf`
- Logs activity in `audit_logs` collection in MongoDB

---

### **2. Bulk Document Generation**
**POST** `/generate_bulk`  
Upload a **CSV file** with columns matching placeholders (e.g., `name, position, date`).  
Generates multiple PDFs and stores audit logs.

---

## **Output Explanation**
✅ **PDF Output**:  
For the sample request above, the **Offer Letter PDF** will look like:
```
Dear John Doe,

We are pleased to offer you the position of Software Engineer starting on 2025-08-26.

Regards,
Company HR
```

✅ **Audit Log in MongoDB**:
```json
{
  "user": "Admin",
  "template": "offer_letter",
  "timestamp": "2025-08-26T10:45:00",
  "file": "output.pdf"
}
```

---

## **Screenshots**
(Add screenshots of your app interface or sample PDF output here.)

---

## **Future Enhancements**
- Add Email Sending Feature  
- Add Role-Based Authentication  
- Add Web UI for Template Management and Preview  
