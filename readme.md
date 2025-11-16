AI Web Scraper & Presentation Generator

    This is a single-page web application that provides a complete, interactive interface for scraping web data, refining it, visualizing it, and exporting it into multiple formats, including AI-generated PowerPoint presentations.

    The application guides the user through a clear, 4-step workflow: Setup → Scrape → Refine → Export.

Features

    Interactive Workflow: A dynamic flowchart at the top visually tracks your progress through the application.

    Simulated Scraping: Choose from multiple data sources (Hacker News, Quotes) and select the number of items to fetch.

    Data Refinement: After scraping, you get a clean table of results. You can delete any unwanted rows before exporting.

    AI-Powered Summaries: Uses the Google Gemini AI to analyze your refined data and generate a concise title and summary bullet points.

    Multi-Format Export:

        PowerPoint (.pptx): Automatically generates a presentation with a title slide and a content slide using the AI summary.

        Excel (.xlsx): Exports the refined data directly into an Excel spreadsheet.

        CSV (.csv): Exports the data as a comma-separated value file.

    Data Visualization Dashboard:

        Dynamic Charts: Instantly visualize your refined data as a Bar Chart or a Pie Chart.

        Download Charts: Download the current chart view as a .png image for your reports.

    Single-File Application: The entire tool is self-contained in a single index.html file and runs in any modern browser.

How to Use

    Save the File: Download or save the index.html file to your computer.

    Get Your API Key:

        Go to Google AI Studio.

        Sign in and create a new API key.

    Open the App: Double-click the index.html file to open it in your web browser (e.g., Chrome, Firefox, Edge).

    Follow the Workflow:

        Step 1 (Setup): Paste your Google AI API key and click "Save Key."

        Step 2 (Scrape): Choose a data source, select the number of items, and click "Scrape Data."

        Step 3 (Refine): Review the data in the table. Click the red trash can icon on any row to delete it. When ready, click "Go to Export."

        Step 4 (Export):

            View the visual chart (switch between Bar/Pie).

            Click "Download" to save the chart as a PNG.

            Click "Download CSV", "Download Excel", or "Generate AI PPT" to get your final files.

Technologies Used

    HTML5 & CSS3: For the main structure and layout.

    Tailwind CSS: For all styling and UI components.

    JavaScript (ES6+): For all application logic, interactivity, and API calls.

    Google Gemini API: For all AI-powered summarization features.

    Chart.js: For creating the dynamic and downloadable Bar and Pie charts.

    PptxGenJS: For generating the .pptx PowerPoint files directly in the browser.

    SheetJS (xlsx.full.min.js): For generating the .xlsx Excel files.