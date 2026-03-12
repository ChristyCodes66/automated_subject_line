# Outlook Subject Line Automation (VBA)

Automates Outlook email subject lines using VBA.
When a new email is opened, the macro automatically inserts a predefined subject based on the sender account. Optional dynamic input (e.g., contract numbers) can be added to standardize subject formatting and reduce manual work.

This solution is designed for **Outlook Classic on Windows** and runs automatically once macros are enabled.

## Features

* Automatic subject line insertion when opening a new email
* Different subject templates per sender account
* Optional dynamic input (e.g., contract numbers)
* Does not overwrite manually entered subjects
* Lightweight solution using native Outlook VBA


## Requirements

* Outlook Classic (Windows)
* VBA macros enabled
* Access to the Outlook VBA editor (`ALT + F11`)

> Note: The New Outlook currently does not support VBA macros.

---

## Installation

1. Open Outlook.
2. Press **ALT + F11** to open the VBA editor.
3. In the left sidebar, double-click **ThisOutlookSession**.
4. Paste the macro code into the window.
5. Save the project (`CTRL + S`).
6. Restart Outlook.
7. Enable macros when prompted.

The automation will now run whenever a new email window is opened.

---

## Example Behavior

| Sender Account                                    | Generated Subject       |
| ------------------------------------------------- | ----------------------- |
| [support@company.com](mailto:support@company.com) | `Support Request –`     |
| [sales@company.com](mailto:sales@company.com)     | `Sales Inquiry –`       |
| [info@company.com](mailto:info@company.com)       | `Information Request –` |

Optional prompt example:

```
Contract Number 4711 – Sales Inquiry –
```

---

## How It Works

The macro listens for the creation of a new email inspector window.
When a new message is opened and the subject field is empty, the script detects the default sending account and inserts the appropriate subject template.

Manual subject lines are preserved and never overwritten.

---

## Limitations

* The subject is generated based on the **default sending account** at the time the email window opens.
* Changing the "From" account after opening the email will not automatically update the subject.
* Requires macros to remain enabled in Outlook.

---

## License

This project is licensed under the MIT License.

---

## Author

Created as a lightweight Outlook automation tool to standardize email subject lines and reduce repetitive manual typing.
