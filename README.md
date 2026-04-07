## Zoom Room Health Monitor & Alerting System

![Python](https://img.shields.io/badge/Python-3.10+-blue.svg)
![Zoom API](https://img.shields.io/badge/Zoom-Server--to--Server_OAuth-2D8CFF.svg)
![Google Apps Script](https://img.shields.io/badge/Google_Apps_Script-JavaScript-F4B400.svg)
![Status](https://img.shields.io/badge/Status-Archived_%2F_Proof_of_Concept-yellow.svg)

## Project Overview
This project was developed to automate the health monitoring of enterprise Zoom Rooms. Instead of requiring IT staff to manually log into the Zoom Web Portal daily to check for disconnected hardware, this system programmatically fetches room telemetry, filters out the "noise," and delivers a targeted Excel report via email every morning before business hours.

> Status Update (2026):** *This custom solution was successfully prototyped and deployed locally. It has since been paused due to the release of native vendor tools that provide similar functionality. This repository serves as a portfolio piece demonstrating API integration, data orchestration, and hybrid-cloud automation.*

Key Features
* **Smart Region Filtering:** Only targets rooms in specific geographic locations using string matching on room names and location hierarchies.
* **Strict "Traffic Light" Logic:** Differentiates between a room that is truly `OFFLINE` (network dead/power loss) vs a room with a minor `WARNING`, reducing alert fatigue.
* **Dead-Drop Architecture:** Uses a decoupled system where a Python engine generates reports and a separate Google Apps Script handles email distribution, connected via cloud storage.

## Repository Contents
* `offline_rooms_report.py`: The core Python engine for API calls, data filtering, and Excel generation.
* `email_automation.gs`: The Google Apps Script used for reading cloud files and triggering SMTP emails.
* `.env.example`: Template for storing Zoom OAuth credentials and folder paths.

## Zoom API Setup
To run this script, you must create a private app in your Zoom environment to generate the necessary API credentials.
1. Go to the [Zoom App Marketplace](https://marketplace.zoom.us/).
2. Click **Develop** -> **Build App**.
3. Create a **Server-to-Server OAuth** app.
4. Under **App Credentials**, copy your `Account ID`, `Client ID`, and `Client Secret`.
5. Under **Scopes**, you must add the following permissions:
   * `dashboard:read:list_zoomrooms:admin`
   * `zoom_rooms:read:list_devices:admin`
6. Activate the app.

## How to Run 
1. Clone the repository.
2. Install dependencies: `pip install pandas requests python-dotenv xlsxwriter`
3. Rename `.env.example` to `.env` and input your Zoom Account ID, Client ID, and Client Secret.
4. Run `python offline_rooms_report.py`
5. Map a scheduled task or cron job to execute the script daily.
