# Equipment Testing Map — Excel update version

## What is included
- `index.html`, `style.css`, `app.js`: interactive Leaflet map.
- `data.json`: bundled facility-address reference and starting equipment data.
- `prepare_data.py`: optional Python utility for rebuilding the bundled data.
- `requirements.txt`: Python dependencies for the optional utility.

## Run the app
1. Extract this ZIP into a folder.
2. Open Anaconda PowerShell Prompt (or PowerShell) and change to that folder, for example:
   `cd "C:\Users\YourUsername\Documents\equipment_testing_map_update"`
3. Start the local web server: `python -m http.server 8000`
4. Open `http://localhost:8000` in your browser. Keep the terminal window open while using the map.

## Update with a new equipment Excel workbook
1. Open the map in your browser.
2. Click **Load updated equipment Excel** at the top.
3. Select the latest equipment-list `.xlsx` or `.xls` file exported from the online app.
4. The app reads the `Not Completed` worksheet when present (otherwise it reads the first worksheet). It expects these columns: `FACILITY`, `UNIT`, `DEPARTMENT`, `MODALITY`, `TYPE`, `FREQUENCY`, and `Month_Due`. `PARENT` is optional.
5. The app matches `FACILITY` values to the facility-code suffix in the bundled location reference (for example, `ACPANN` matches `ACP - ACPANN`). It reports how many equipment rows matched and how many did not.
6. The map refreshes using the newly imported equipment data. Facility addresses remain in the bundled `data.json`; you do not need to select the address workbook each time.

The import happens in the current browser session. It does not overwrite `data.json` or change the original Excel file. To restore the original bundled equipment list, click **Reload bundled data**. To make the new equipment list the default for every future browser session, rebuild the bundled `data.json` using the optional Python workflow below.

## Optional: rebuild the bundled data files
Place the latest `Locations.xlsx` and `Testing_Lists.xlsx` in this folder, then run:
`python prepare_data.py --locations Locations.xlsx --testing Testing_Lists.xlsx`
Refresh the app afterwards. Python dependencies: `pip install -r requirements.txt`.

## Geocoding and map markers
The map automatically geocodes facilities that have equipment records, using the public OpenStreetMap Nominatim service at approximately one request per second. Coordinates are cached in browser local storage, so previously located sites appear immediately on later visits. New or changed addresses may require another lookup. This public geocoder is suitable only for this small prototype; for organization-wide deployment, use an approved geocoding provider and shared saved coordinates.

## Security / organization access
This prototype is intended for local testing. Do **not** publish `data.json` or the workbooks in a public GitHub repository. GitHub Pages is public by default. For organization-only use, host the application and data behind your organization's authenticated SharePoint/Microsoft 365 environment or another approved private hosting solution.
