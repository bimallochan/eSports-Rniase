# RNIASE Annual Athletic Meet 2027 — Registration & Admin Portal

A lightweight web application built for learning purposes to manage event registrations for the **RNIASE Annual Athletic Meet 2027**. It uses a static HTML/JS frontend deployed on Vercel backed by Google Sheets and Google Apps Script.

**Live Site:** [esports-rniase.vercel.app](https://esports-rniase.vercel.app)

---

## Features
- **Registration Form (`index.html`):** Collects student details (Full Name, Roll Number, Gender, Course/Class, Year/Semester, Mobile Number, and selected events) and submits them directly to Google Sheets.
- **Admin Dashboard (`admin.html`):** Fetches live registration entries from the Google Apps Script Web App API for viewing and management.
- **Automated Sheet Backend (`Code.gs`):** Generates formatted Registration IDs (prefixed with `RNIASE-2027`), organizes data into sheets including `Registrations`, `Dashboard`, `Admin_Control`, and `Sport_Wise_Data`, and provides a custom **Athletic Meet Admin** menu inside Google Sheets.

---

## Repository Structure
| File | Description |
| :--- | :--- |
| `index.html` | Student-facing registration form |
| `admin.html` | Admin dashboard connected to the Google Apps Script API |
| `Code.gs` | Google Apps Script backend for handling `GET`/`POST` requests and sheet setup |
| `SETUP_GUIDE.md` | Original setup instructions |

---

## Setup & Deployment Summary
1. **Google Sheets Backend:** Create a Google Sheet, open **Extensions → Apps Script**, paste `Code.gs`, and run `setupAll` to initialize all tabs and headers.
2. **Deploy Web App:** Deploy the script as a Web App (`Execute as: Me`, `Who has access: Anyone`) and copy the Web App URL.
3. **Connect Frontend:** Replace the `API_URL` in both `index.html` and `admin.html` with your deployed Web App URL.
4. **Host on Vercel:** Import this repository into Vercel and deploy as a static site.

---

## Credits
Forked from [hellohkvision/aSports-Rniase](https://github.com/hellohkvision/aSports-Rniase) for educational and learning purposes.
