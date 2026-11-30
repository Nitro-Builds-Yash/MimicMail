<div align="center">

# ✉️ MimicMail — Humanized Outreach Engine

**Next-Generation, Clinical-Grade & Academic Outreach Automation Platform with Stealth Browser Emulation**

<p align="center">
  <img src="assets/pulsus_logo.png" alt="MimicMail Logo" width="280"/>
</p>

[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB?style=for-the-badge&logo=python&logoColor=white)](https://www.python.org/)
[![Playwright](https://img.shields.io/badge/Engine-Playwright%20Stealth-2EAD33?style=for-the-badge&logo=playwright&logoColor=white)](https://playwright.dev/)
[![Concurrency](https://img.shields.io/badge/Concurrency-3x%20Parallel%20Sessions-FF6B6B?style=for-the-badge&logo=fastapi&logoColor=white)]()
[![Platform](https://img.shields.io/badge/Platform-Windows%20x64-0078D6?style=for-the-badge&logo=windows&logoColor=white)]()
[![License: MIT](https://img.shields.io/badge/License-MIT-F5A623?style=for-the-badge)](LICENSE)

<br/>

**MimicMail** replaces fragile SMTP relays with genuine, human-like browser automation inside your authenticated webmail client. Engineered to eliminate spam flags, safeguard sender reputation, and dispatch outreach campaigns with organic pacing.

[🚀 Quick Start](#-quick-start) • [✨ Core Features](#-core-features) • [🌐 Supported Providers](#-supported-providers) • [📂 Project Structure](#-project-structure) • [👤 Author](#-author)

</div>

---

## 📌 Executive Summary

Traditional bulk outreach via SMTP frequently triggers spam blacklists, SPF/DKIM strictness failures, and domain reputation penalties. 

**MimicMail** circumvents deliverability degradation entirely by automating actual Chromium browser sessions directly inside your webmail interface. It interacts with the DOM just like a human: clicking compose, selecting fields, typing recipient addresses with natural inter-stroke cadence, applying rich HTML styling in Times New Roman, and executing dispatches across up to **3 parallel accounts simultaneously**.

> [!TIP]
> **Zero Installation for End-Users:** MimicMail is distributed both as a standalone Windows executable (`MimicMail.exe` — runs instantly without Python or CLI) and as clean Python source code for developers.

---

## ✨ Core Features

<table>
  <tr>
    <td width="50%">
      <h3>🌐 Multi-Provider Webmail Engine</h3>
      Native stealth drivers tailored for <b>Zoho Mail</b>, <b>BigRock Titan Email</b>, and <b>BigRock Webmail (Roundcube)</b> with custom domain routing.
    </td>
    <td width="50%">
      <h3>⚡ 3x Parallel Session Concurrency</h3>
      Run 1, 2, or 3 accounts concurrently in isolated browser profiles without session collisions, greenlet conflicts, or memory leaks.
    </td>
  </tr>
  <tr>
    <td width="50%">
      <h3>📁 Dedicated Data per Session</h3>
      Assign independent <code>.xlsx</code> spreadsheets to each session (<b>Session 1 &rarr; Data 1</b>, <b>Session 2 &rarr; Data 2</b>, <b>Session 3 &rarr; Data 3</b>) with dedicated templates and task queues.
    </td>
    <td width="50%">
      <h3>✒️ Universal Bracket Bolding</h3>
      Any content inside <code>{...}</code> or <code>[...]</code> (e.g., <code>{name}</code>, <code>{title}</code>, <code>{journal}</code>, or custom journal titles) is automatically rendered in <b>Bold</b> Times New Roman 16px.
    </td>
  </tr>
  <tr>
    <td width="50%">
      <h3>⏱️ Anti-Bot Humanized Jitter</h3>
      Configurable resting intervals (1.0 to 5.0 mins) augmented with organic randomized jitter (&plusmn;15&ndash;35s) and automatic 40-email cooldown waves.
    </td>
    <td width="50%">
      <h3>🛡️ Thread-Safe Excel Sync</h3>
      Non-destructive live status writing. The moment an outreach succeeds, its exact row is stamped with <code>SENT</code> directly on disk using thread locks.
    </td>
  </tr>
</table>

---

## 🌐 Supported Providers

| Provider | Default Access URL | Supported Interface | Authentication Method |
|:---|:---|:---:|:---:|
| **Zoho Mail** | `https://mail.zoho.com/zm/` | Rich Web Client | Persistent SSO / 2FA Session |
| **BigRock Titan Email** | `https://app.titan.email/` | Titan Modern Suite | Direct Webmail Login |
| **BigRock Webmail** | `https://webmail.yourdomain.com/` | Roundcube / cPanel | SSL-Bypass Webmail |

> [!NOTE]
> For self-hosted BigRock cPanel webmail, MimicMail includes automated SSL certificate error bypass (`--ignore-certificate-errors`), ensuring zero connection crashes on custom or self-signed domains.

---

## 📂 Project Structure

```text
MimicMail/
├── 🚀 Start_MimicMail.bat               # 1-Click launcher (Runs Standalone Executable)
├── 📖 README.md                         # Project documentation and user guide
│
├── 📁 1_Standalone_App/                 # Standalone Windows Executable (No Python needed!)
│   ├── MimicMail.exe                    # Production 64-bit binary
│   ├── assets/                          # Embedded UI templates & assets
│   └── _internal/                       # Core runtime dependencies & Playwright engine
│
├── 📁 2_Source_Code/                    # Python Source Code for Developers
│   ├── zoho_playwright_mailer.py        # Main engine & 3-session GUI application
│   ├── MimicMail.spec                   # PyInstaller build specification
│   ├── requirements.txt                 # Dependencies specification
│   ├── .env.example                     # Environment configuration reference
│   ├── LICENSE                          # MIT License
│   ├── Run_From_Source.bat              # 1-Click launcher for Python source
│   └── assets/                          # UI templates and graphics
│
├── 📁 3_Sample_Data/                    # Ready-to-Test Sample Files
│   ├── Session_1_Recipients.xlsx        # Sample recipient list for Session 1
│   ├── Session_2_Recipients.xlsx        # Sample recipient list for Session 2
│   ├── Session_3_Recipients.xlsx        # Sample recipient list for Session 3
│   └── Sample_Subject_Lines.txt         # Pre-configured subject pool (.txt)
│
└── 📁 4_Documentation/                  # Engineering & Architecture Manuals
    ├── MimicMail_Complete_Project_Architecture_and_Interview_Guide.pdf
    └── Quick_Start_Guide.txt
```

---

## 🚀 Quick Start

### Method 1: Standalone Application (Recommended for Users)

> No Python, Node.js, or command-line setup required!

1. Extract the downloaded `MimicMail_Project.zip`.
2. Double-click **`Start_MimicMail.bat`** (or open `1_Standalone_App` and run `MimicMail.exe`).
3. The modern dark UI will appear immediately.

---

### Method 2: Running from Python Source (For Developers)

#### 1. Clone the Repository
```bash
git clone https://github.com/Nitro-Builds-Yash/MimicMail.git
cd MimicMail
```

#### 2. Create Virtual Environment & Install Dependencies
```bash
# Create virtual environment
python -m venv .venv

# Activate environment (Windows PowerShell)
.venv\Scripts\Activate.ps1

# Install required Python packages
pip install -r requirements.txt

# Install Playwright browser engine
playwright install chromium
```

#### 3. Launch Application
```bash
python zoho_playwright_mailer.py
```
*(Or double-click `Run_From_Source.bat`)*

---

## 🖥️ Operational Workflow

```mermaid
flowchart LR
    A["Select Webmail Provider<br/>(Zoho / Titan / BigRock)"] --> B["Launch 3 Isolated<br/>Browser Sessions"]
    B --> C["Load Dedicated Data<br/>(.xlsx for 1, 2, 3)"]
    C --> D["Upload Subject Pool<br/>(.txt file)"]
    D --> E["Configure Templates<br/>(Universal Bold '{...}')"]
    E --> F["Start Parallel Outreach<br/>(Paced Stealth Dispatch)"]
```

### Step 1: Provider & Session Setup
1. In **Card 1**, select your Webmail Provider (**Zoho Mail**, **BigRock Titan Email**, or **BigRock Webmail**).
2. Choose your Concurrency Mode (**`3 Accounts (Parallel 3x)`**).
3. Click **`🌐 Launch Session 1`**, **`🌐 Launch Session 2`**, and **`🌐 Launch Session 3`** to log in to each respective account. Browser profiles are saved persistently on disk.

### Step 2: Ingest Recipient Spreadsheets
- Click **`📁 Load Data 1 (.xlsx)`** &rarr; Select `Session_1_Recipients.xlsx`.
- Click **`📁 Load Data 2 (.xlsx)`** &rarr; Select `Session_2_Recipients.xlsx`.
- Click **`📁 Load Data 3 (.xlsx)`** &rarr; Select `Session_3_Recipients.xlsx`.

> [!IMPORTANT]
> **Independent Data Safety:** Each session processes its own dataset in parallel. Status updates (`SENT`, `INVALID_EMAIL`, etc.) are recorded exclusively in that session's respective Excel file.

### Step 3: Subject Pool & Template Configuration
1. Click **`📄 Upload .txt Subjects`** and choose a `.txt` file containing your subject variations (one per line). MimicMail randomly picks one per email to prevent spam signature clustering.
2. Configure your templates in the **Template Slots**:
   - **Session 1** uses **Template 1**
   - **Session 2** uses **Template 2**
   - **Session 3** uses **Template 3**
3. **Universal Bold Rule:** Any placeholder or custom text wrapped in `{...}` (e.g., `{name}`, `{title}`, `{journal}`, or `{Special Issue on Applied AI}`) is automatically rendered in **bold** Times New Roman 16px.

### Step 4: Dispatch
1. Set your humanized delay (e.g. `1.0 min` with Jitter enabled).
2. Click **`🚀 START AUTOMATION`**.
3. Real-time progress bars, ratio breakdown canvases, and audit logs display live dispatch metrics across all 3 channels.

---

## 📋 Spreadsheet Column Schema

MimicMail dynamically maps the following standard header variants:

| Column Name | Required | Supported Variants | Description | Example |
|:---|:---:|:---|:---|:---|
| **Email** | **Yes** | `email`, `e-mail`, `mail`, `email_id`, `recipient email` | Recipient address | `dr.vance@nanotech-lab.org` |
| **Name** | **Yes** | `name`, `author name`, `recipient name`, `full name` | Full recipient name | `Dr. Eleanor Vance` |
| **Title** | **Yes** | `title`, `paper title`, `article title`, `role`, `job title` | Paper or role | `Advancements in Nanomaterials` |
| **Journal** | Optional | `journal`, `journal name`, `publication`, `journal title` | Target journal | `Journal of Applied Physics` |
| **Status** | Auto | `status` | Auto-created on dispatch | Written dynamically as `SENT` |

---

## 🔒 Security & Privacy

- **Zero Credential Storage:** MimicMail does not log, serialize, or transmit passwords. All logins occur natively inside local Chromium browser profiles.
- **Local Isolation:** Profiles are stored strictly in local user directories and are fully ignored by `.gitignore` to prevent any remote repository leaks.
- **Open Source Transparency:** The entire codebase is open, readable Python with no external telemetry or proprietary tracking.

---

## 👤 Author

<div align="center">

### **Yash**
*Lead Architect & Core Developer*

[![GitHub](https://img.shields.io/badge/GitHub-Nitro--Builds--Yash-181717?style=for-the-badge&logo=github&logoColor=white)](https://github.com/Nitro-Builds-Yash)

</div>

---

## 📄 License

This project is licensed under the [MIT License](LICENSE) — free for academic, personal, and commercial modification.
