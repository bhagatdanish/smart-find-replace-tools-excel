# Smart Tools Excel Add-in Installation Guide

This add-in provides advanced productivity tools for Excel 365, including Smart Find & Replace and a Case Change toolkit.

## Prerequisites
- Node.js (v16 or later)
- Microsoft Excel 365

## Development Setup

1. **Install Dependencies**:
   ```bash
   npm install
   ```

2. **Generate SSL Certificates** (Required for Office Add-ins):
   ```bash
   npx office-addin-dev-certs install
   ```

3. **Start the Development Server**:
   ```bash
   npm start
   ```
   This will start the webpack dev server and attempt to sideload the add-in into Excel.

## Manual Sideloading (Production/Testing)

### Option 1: Excel on the Web (Easiest)
1. Open [Excel Online](https://office.com/launch/excel).
2. Create a new workbook.
3. Go to the **Insert** tab.
4. Select **Add-ins** -> **Manage My Add-ins** -> **Upload My Add-in**.
5. Select your `manifest.xml` file.

### Option 2: Excel Desktop (Windows - Shared Folder)
The "Upload" button is often missing in Desktop. Use this method instead:
1. **Create a Folder**: Create a folder on your computer (e.g., `C:\ExcelAddins`).
2. **Copy Manifest**: Copy your `manifest.xml` to this folder.
3. **Share Folder**: Right-click the folder -> **Properties** -> **Sharing** -> **Share**. Add yourself and click **Share**. Copy the **Network Path** (e.g., `\\YourPC\ExcelAddins`).
4. **Configure Excel**:
   - Open Excel Desktop.
   - Go to **File** -> **Options** -> **Trust Center** -> **Trust Center Settings...** -> **Trusted Add-in Catalogs**.
   - In **Catalog URL**, paste the Network Path.
   - Click **Add catalog**. Check **Show in Menu**.
   - Click **OK** and restart Excel.
5. **Insert Add-in**:
   - Go to **Insert** -> **My Add-ins** -> **Shared Folder**.
   - Select **Smart Tools** and click **Add**.

### Option 3: Developer Command Line
If you have Node.js installed, you can force-load it:
```bash
npm start
```


## Usage
- Look for the **Smart Tools** tab in the Excel Ribbon.
- Click **Open Task Pane** to access the Find & Replace and Case Change tools.
