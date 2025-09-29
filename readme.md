Step-by-Step Guide for Content Controls Setup

1. Setting Up Your Word Template
   Enable the Developer Tab (if not already visible):

File → Options → Customize Ribbon
Check "Developer" in the right panel
Click OK

Add Content Controls to your template:

Place cursor where you want the first field
Go to Developer tab → Controls group
Click Rich Text Content Control (Aa icon) or Plain Text Content Control
Right-click the control → Properties
Set the Title to something meaningful like "Field1" or "Name"
Optionally set a Tag (but we're using Title for this method)
You can also set placeholder text that shows when empty
Repeat for your second field

2. Content Control Types to Use
   Recommended controls for data entry:

Plain Text Content Control - for single-line text
Rich Text Content Control - for formatted text
Date Picker Content Control - for dates
Drop-Down List Content Control - for predefined options

3. Example Template Setup
   Your Word template might look like this:
   Employee Information Form

Name: [Content Control with Title="Name"]
Position: [Content Control with Title="Position"]

Dear [Content Control with Title="Name"],

Your role as [Content Control with Title="Position"] begins... 4. Updated Code Features
The improved code now includes:

Case-insensitive matching - "Name", "name", "NAME" all work
Multiple title variations - supports common field names
Debug output - shows what's being filled in the Immediate Window
Better error handling - reports unmatched controls

5. How to Customize for Your Fields
   In the FillWordTemplate function, update these lines to match your Content Control titles:
   vbCase "field1", "name", "firstname" ' Add your actual titles here
   cc.Range.Text = field1

Case "field2", "position", "title", "role" ' Add your actual titles here
cc.Range.Text = field2 6. Testing Your Setup

First, run ListContentControlsInTemplate() to see all controls in your template
Check the Immediate Window (Ctrl+G in VBA) to see the output
Update the case statements to match your actual Content Control titles
Run FillWordTemplatesFromExcel() to generate documents

7. Pro Tips for Content Controls

Use descriptive titles like "EmployeeName" instead of "Field1"
Set placeholder text to guide users: "Enter employee name here"
Lock the content control (in Properties) to prevent accidental deletion
Use consistent naming across similar templates
