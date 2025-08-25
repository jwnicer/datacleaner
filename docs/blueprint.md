# **App Name**: DataDoctor

## Core Features:

- Data Upload: Upload data from CSV or XLSX files.
- Data Display: Display the dataset in a tabular format with column headers.
- Data Type Selection: Allow users to specify and override the data type for each column (string, number, integer, date, boolean, email, url).
- Rule Definition: Define rules for each column to ensure data quality (e.g., required, trim whitespace, normalize whitespace, lowercase, uppercase, title case, valid email format, valid URL format, numeric cast, number range, date parse, unique, match regex).
- Issue Detection and Display: Show the issues that were detected (row number, column, and type of issue) using defined rules before cleaning.
- Data Cleaning: Apply the configured rules and transforms to clean the dataset, addressing issues like formatting inconsistencies or invalid data.
- Data Export: Download the cleaned dataset as a CSV or XLSX file.

## Style Guidelines:

- Primary color: Dark indigo (#3F51B5) to evoke trust and stability.
- Background color: Very light grayish-blue (#F0F4FF), almost white, to maintain focus on the data.
- Accent color: Soft lavender (#C5CAE9) to complement indigo and highlight key interactive elements.
- Body and headline font: 'Inter', a grotesque-style sans-serif, for its modern and neutral appearance that ensures readability across the application.
- Code font: 'Source Code Pro' for displaying code snippets.
- Use a consistent set of data-related icons from a library like FontAwesome or Material Icons to represent file types, actions, and data types.
- Employ a clear, tabular layout for data presentation. Ensure that columns are sortable and easily navigable.