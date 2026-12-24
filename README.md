# Employee Benefits Manager

This project provides a tabbed Tkinter application for managing employee
benefits and compensation data, including time off, performance reviews,
deductions, raises/bonuses, reminders, charts, and a dedicated Gantt timeline view.

## Project Structure

- **employee_benefits.py**: Main tabbed Tkinter application with CRUD,
  imports/exports, reminders, charts, and settings.
- **employee.py**: Defines the `Employee` class and its compensation and
  insurance calculations.
- **json_files/employee_benefits_records_private.json**: Persistent GUI data store for
  app records and settings (private).
- **data/employee_benefits_records_public.json**: Published fictional demo records.
- **json_files/employee_benefits_records_public.json**: Local PUBLIC edits and settings.
- **payroll.py**: Standalone payroll totals example using its employee map.
- **tests/test_employee_benefits.py**: Pytest unit and GUI interaction tests.
- **requirements.txt**: Dependency list (includes `pytest`, `matplotlib`,
  `mplcursors`, `openpyxl`, and `tkcalendar`).
- **LICENSE.txt**: MIT license.

## Installation

1. Clone the repository:
    ```sh
    git clone https://github.com/theOrganizedMind/employee-benefits.git
    cd employee-benefits
    ```

2. Install the listed packages:
    ```sh
    pip install -r requirements.txt
    ```

## Usage

### Employee Benefits GUI

**Existing users:** Before running this version, close the app and rename
`json_files/employee_benefits_records.json` to
`json_files/employee_benefits_records_private.json`. Do not overwrite an existing
destination. The records format is unchanged.

Run the application from the project directory:

```sh
python employee_benefits.py
```

### Try the demo without a database

The app uses local JSON. It always opens **PRIVATE**, which starts empty if
there is no private records file. Select **Open PUBLIC examples**
and confirm to explore sample records. Try selecting an employee in **Admin**,
editing the notes, and clicking **Update**. PUBLIC changes are saved locally,
not to the published examples. To reset the demo, close the app and remove
only `json_files/employee_benefits_records_public.json`.

Use **only fictional information** in PUBLIC. Stop screen sharing before
returning to PRIVATE. Switching discards unsaved forms. Use Ctrl+Tab to
navigate. Imports are PRIVATE only; exports in both modes are unmasked.
Keep exports and `json_files/` out of version control. The workspace switch
does not encrypt files or provide access control.

The GUI includes these tabs:

- **Dashboard**
  - Current-year benefits totals, active employee count and upcoming reminders
  - Refreshing the dashboard or charts does not save data
- **Time Off**
  - Track Vacation, Sick, and Not Paid requests
  - Automatically calculate duration from Start/End dates
  - Warn when new requests overlap existing time off for the same employee
  - Group/sort by Year and Employee Name
  - Import/export CSV and XLSX, plus downloadable templates
- **Performance**
  - Track review date, rating, summary, and notes
  - Uses a 1-5 rating dropdown
  - Import/export CSV and XLSX, plus downloadable templates
- **Deductions**
  - Track BCBS, Loan, and Child Support deductions
  - Weekly deduction formula:
    `(Monthly Amount - Employer Contribution) / 4`
  - Import/export CSV and XLSX, plus downloadable templates
- **Raises & Bonuses**
  - Track Raise and Bonus records with from/to compensation and yearly deltas
  - Auto-populates From amounts from selected employee compensation
  - Import/export CSV and XLSX, plus downloadable templates
- **Admin**
  - Manage employee IDs, titles, DOB, driver license/state, hire/termination, pay type/pay, status, and notes
  - Employee IDs auto-increment from `001` and remain unique
  - Title uses an editable dropdown (choose an existing title or type a new one)
  - Status dropdown supports `Active`, `Inactive`, and `All` for filtering/search
  - To rehire an employee, select their row, set Status to `Active`, erase the
    Termination Date, and click **Update**. The date stays blank after restarting.
  - Includes **Driver List** export for active employees with title `Driver`
  - Import/export CSV and XLSX, plus downloadable templates
- **Reminders**
  - Show upcoming time off and hire-date anniversaries
  - Export reminder view to CSV/XLSX
- **Charts**
  - Launch standalone matplotlib dashboard windows (outside table view)
  - Includes Payroll, Raises & Bonuses, and Deductions dashboards
  - Each dashboard uses a 2x2 subplot layout with mixed chart types:
    line charts, bar charts, pie charts, and KPI summary panels
  - Bar and line charts include light horizontal gridlines for readability
  - Interactive hovertips are enabled on bar and line charts via `mplcursors`
  - Yearly summary metrics include payroll, raises/bonuses, time off, and deductions
- **Gantt Chart**
  - Displays a dedicated Time Off Gantt timeline using an in-app canvas view
  - Shows one daily tick across the next 30 days starting from today
  - Includes a Time Off detail treeview below the chart

- **Settings**
  - Save a theme and table date format separately in each workspace
  - Set default vacation hours, sick hours and employer contribution for
    forms and annual resets. Forms and files keep YYYY-MM-DD dates.

Employee name fields use autosuggest after at least 5 typed characters.
Date fields use `tkcalendar` when available, with `YYYY-MM-DD` entry fallback.

## Testing

Run the test suite with:

```sh
pytest -q
```

Tests include:

- Unit tests for core validation/calculation utilities
- GUI tests for Tkinter interactions (autosuggest, settings defaults, layout,
  deduction calculations, annual reset behavior)

If Tk cannot be initialized in your environment, GUI tests are skipped.

### Payroll Totals Script

To run the standalone payroll totals example:

```sh
python payroll.py
```

## Contributing

1. Fork the repository.
2. Create a new branch (`git checkout -b feature-branch`).
3. Make your changes.
4. Commit your changes (`git commit -am 'Add new feature'`).
5. Push to the branch (`git push origin feature-branch`).
6. Create a new Pull Request.

## License

This project is licensed under the MIT License. 
See the LICENSE.txt file for details.
