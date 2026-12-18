# To-Do List Application

**Technology:** Python, Tkinter, OpenPyXL and Microsoft Excel.

## Features
- Add a task
- View tasks in a table (Treeview)
- Search tasks by name
- Update a selected task
- Delete a selected task
- Clear input fields
- Store tasks automatically in an Excel file (`tasks.xlsx`)
- Validate required fields and date format

## Task fields
- Task Name
- Date (YYYY-MM-DD)
- Priority (Low, Medium, High)
- Status (Pending, In Progress, Completed)

## Run in VS Code on Windows
1. Extract this ZIP file.
2. Open the extracted `To_Do_List_Application` folder in VS Code.
3. Open **Terminal > New Terminal**.
4. Install OpenPyXL:
   ```bash
   python -m pip install -r requirements.txt
   ```
5. Run:
   ```bash
   python main.py
   ```
6. The `tasks.xlsx` file is created automatically in the same folder.

## How to use
- Fill in Task Name and Date, then choose Priority and Status.
- Click **Add Task** to save a task.
- Select a row in the table to load it into the form.
- Change the details and click **Update Task**.
- Select a row and click **Delete Task** to remove it.
- Search by task name using the search box.
- Click **Show All** to display every task again.

**Note:** Close `tasks.xlsx` in Microsoft Excel before adding, updating, or deleting tasks in the application.
