# Smart Tools Excel Add-in (C# VSTO) Installation Guide

This add-in is built using **C# and VSTO (Visual Studio Tools for Office)** to provide a true COM-style DLL integration with Microsoft Excel.

## Prerequisites
- **Visual Studio 2019 or 2022** with the "Office/SharePoint development" workload installed.
- **Microsoft Excel Desktop** (Windows).

## Project Location
The full source code and Visual Studio solution are located in:
`c:\Users\bhaga\Downloads\adil\SmartTools_VSTO\`

## How to Build and Install (DLL Style)

1. **Open the Solution**:
   Double-click `SmartTools.sln` to open the project in Visual Studio.

2. **Restore NuGet Packages**:
   Visual Studio will automatically restore necessary references (like Microsoft Office Interop).

3. **Build the Solution**:
   - Set the configuration to **Release**.
   - Go to **Build** -> **Build Solution**.

4. **Deploy for Testing (Auto-Install)**:
   - In Visual Studio, go to **Build** -> **Deploy Solution**.
   - This will register the `.dll` as a COM Add-in on your machine.
   - Open Excel, and you will see the **Smart Tools** tab in the Ribbon.

5. **Manual Deployment (Production)**:
   - The compiled files will be in `bin\Release\`.
   - To install on another machine, you would typically run the `SmartTools.vsto` file or use a Windows Installer (MSI) project.

## DLL Style Deployment (Fast Registration)

If you want to deploy the Add-in as a DLL on your machine without manually configuring Excel options:

1. **Build the Project** in **Release** mode in Visual Studio.
2. **Open PowerShell as Administrator**.
3. **Navigate to the VSTO folder**:
   ```powershell
   cd "C:\Users\bhaga\Downloads\adil\SmartTools_VSTO"
   ```
4. **Run the Registration Script**:
   ```powershell
   .\register.ps1
   ```
5. **Restart Excel**. The "Smart Tools" tab will now be permanently available in your Ribbon.

## Manual Registration (COM Add-in)
If you prefer to see the registration in the registry, the script creates keys under:
`HKEY_CURRENT_USER\Software\Microsoft\Office\Excel\Addins\SmartTools`

## Troubleshooting
- **Ribbon not showing?** Go to **File -> Options -> Add-ins -> COM Add-ins -> Go** and ensure "SmartTools" is checked.
- **Load Error?** Ensure you have the **VSTO Runtime** installed (standard with Office).
