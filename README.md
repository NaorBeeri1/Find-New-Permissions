# Find New Permissions

A GUI-based PowerShell automation tool designed to streamline Active Directory administration by comparing the security group memberships of two individual users. 

Built with Windows Forms, the application highlights access discrepancies and automatically exports unique permissions to separate tabs in an Excel spreadsheet for easy auditing.

## Features
* **Windows Forms UI:** Clean, intuitive desktop interface for rapid data entry.
* **Automated AD Resolution:** Queries target user identifiers, strips complex Canonical Names (`CN=`), and isolates missing group objects.
* **Excel Reporting:** Automatically generates and saves an `.xlsx` workbook mapping unique assignments directly to your desktop.
* **Pre-flight Error Checks:** Detects missing RSAT administration modules and invalid user accounts.

## Prerequisites
* **Windows OS** with PowerShell 5.1+
* **RSAT Active Directory Tools** installed (`ActiveDirectory` module)
* **Microsoft Excel** installed (uses the `Excel.Application` COM object)

## Usage
1. Open Git Bash or a PowerShell console and run the script.
2. Enter the target account identifiers into the **First Username** and **Second Username** fields.
3. Click **Compare**. 
4. Find your generated audit report saved on your desktop as `AD_Group_Comparison.xlsx`.
