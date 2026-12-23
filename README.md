# Runbook Excel Finder for Microsoft Edge

A Microsoft Edge Manifest V3 extension that searches `.xlsx` runbooks locally and displays complete matching rows with their worksheet and Excel row number.

## Load in Microsoft Edge

1. Open `edge://extensions`.
2. Turn on **Developer mode**.
3. Select **Load unpacked** and choose this folder.
4. Open the extension, select an `.xlsx` workbook, enter search words, and select **Search workbook**.

Separate words with commas or new lines. Matching is case-insensitive and returns rows containing **any** of the words. Workbook data is processed locally in the extension; it is not uploaded.

The extension reads standard `.xlsx` ZIP archives using browser APIs and does not require network access or extra permissions.
