![NVDA Logo](https://www.nvaccess.org/files/nvda/documentation/userGuide/images/nvda.ico)

# AbsoluteFileAndFolder

Save your favorite files and folders once, then open any of them in seconds, from anywhere.

**author:** chai chaimee

**url:** https://github.com/chaichaimee/AbsoluteFileAndFolder

## Introduction

AbsoluteFileAndFolder gives you a personal shortcut list for the files and folders you use most. While you are in Windows Explorer, you capture the file or folder you are standing on, give it a name of your choice, and it is saved. From then on, one key press brings up your list, wherever you are on the computer, and you open any saved item without browsing through drives and folders again.

Your saved items are organized into categories, can be pinned to the top, filtered by file type, searched by name, and reordered. The add-on also remembers what you opened recently, can run programs as administrator, and can reopen your folders automatically after you restart your computer.

## Hot Keys

**Windows+Backspace**

- Single Tap : Open Absolute Folders
- Double Tap : Open Absolute Files

If the dialog you ask for is already open, it is brought to the front instead of being opened a second time.

### Inside the Dialogs

**Escape**

- Close the dialog

**Delete**

- Remove the selected item from your saved list (with confirmation)

**Alt+N**

- Turn the display of the pin label on or off

**Shift+Up Arrow / Shift+Down Arrow**

- Move the selected saved item up or down (available when the order is set to Custom order)

**Enter** (or double-click)

- Open the selected item

## Features

### Absolute Folders and Absolute Files

The add-on has two separate managers. **Absolute Folders** holds your saved folders, and **Absolute Files** holds your saved files. Each one has two tabs: **Saved** (your own list) and **Recent** (the last 20 items you opened).

Both dialogs close by themselves after 15 seconds without any activity, with a short low beep, so they never stay in your way.

### Saving a File or Folder

The add-on reads the item you are on in Windows Explorer at the moment you press the hot key. In Absolute Folders it captures the folder that is currently open in Explorer. In Absolute Files it captures the file that currently has focus in Explorer.

**Example:** you are inside *D:\Projects\Reports* in Explorer and want a quick way back to it.

1. Press **Windows+Backspace** once to open Absolute Folders.
2. Activate the **Add** button (Alt+A).
3. Type a display name, or accept the suggested name, which is the folder name.
4. Press **Enter**. The folder is saved in the current category.

Saving a file works the same way: select the file in Explorer, press **Windows+Backspace** twice, then use **Add**.

If a name is already used in the same category, you are told and nothing is overwritten. If you opened the dialog from somewhere other than Explorer, there is nothing to capture, and the Add button reports that no folder or file is selected in Explorer.

### Opening Items

Select an item and press **Enter**, double-click it, or use the **Open** button (Alt+O). The dialog closes and the folder opens in Windows Explorer, or the file opens in its default program. Every item you open is added to the Recent tab, with the newest first.

You can also open items directly from the Recent tab. Items that no longer exist on disk are not opened.

### Search

Each tab has a **Search** box. Type part of a name and the list narrows to the matching items. After you stop typing, NVDA announces how many matches were found, or how many folders or files are in the list when the box is empty.

### Categories

Categories let you group your saved items, for example Work, Music or Tax. Every list starts with a category called **All**, which cannot be renamed or deleted. The category you used last is selected the next time you open the dialog.

Open the context menu of the **Category** box (Applications key or Shift+F10) to use these commands:

- **Add Category** : create a new category.
- **Edit Category** : rename the selected category.
- **Delete Category** : delete the selected category together with everything saved in it (with confirmation). You can also press **Delete** while the Category box is focused.
- **Open All Folders in Category** (in Absolute Files: **Open All Files in Category**) : open every folder or file in the category in one go.

**Example: open a whole workspace at once.**

1. Save all the folders of one project in a category named after the project.
2. Open Absolute Folders and select that category.
3. Open the context menu of the Category box and choose **Open All Folders in Category**.
4. Confirm the question that shows how many folders will be opened.
5. The dialog closes and every folder of the category opens one after another.

Items that no longer exist are skipped, and if nothing in the category can be opened you are told so.

To move a saved item to a different category, open its context menu, choose **Move to category**, and pick the target category. The item keeps its pin. If the target category already has an item with the same name, the move is refused.

### Pin to Top

Open the context menu of a saved item and choose **Pin to top** to keep it at the top of its category. Choose **Unpin** to release it. Pinned items are announced with the word "pin" after their name. The **Show Pin** check box (Alt+N) turns this spoken label on or off.

### Sorting and Custom Order

The sort box offers three choices:

- **Custom order** : your own order.
- **Ascending, a-z**
- **Descending z-a**

Pinned items always stay above the others. With Custom order selected, press **Shift+Up Arrow** or **Shift+Down Arrow** on a saved item to move it, or use **Move Up** and **Move Down** in its context menu. A pinned item moves only among the pinned items, and an unpinned item moves only among the unpinned ones. NVDA says when an item cannot move further.

### Rename and Remove

Use **Edit** (Alt+E) to give a saved item a new display name. Use **Remove** (Alt+R) or the **Delete** key to remove it from your list after confirming. Only the shortcut is removed; the real file or folder on your disk is never touched.

### Show Paths (Absolute Folders)

In Absolute Folders, the **Show paths** check box (Alt+S) adds the full location of each item to the list, next to its name.

### Filter by File Type (Absolute Files)

Absolute Files has a **Filter Type** box at the top. It applies to both the Saved and the Recent tabs. The choices are:

- **All** : every file.
- **Audio** : mp3, wav, flac, m4a, ogg
- **Video** : mp4, mkv, avi, mov
- **Document** : pdf, docx, txt, xlsx, pptx
- **Code** : py, cpp, java, js, html, css
- **Exe** : exe, bat, cmd, msi

### Run as Administrator (Absolute Files)

For programs and scripts (exe, bat, cmd, msi), the context menu of an item, in the Saved tab or the Recent tab, offers **Run as Administrator**.

1. Select the program in your list.
2. Open its context menu (Applications key or Shift+F10).
3. Choose **Run as Administrator**.
4. Confirm the Windows security prompt if it appears. The dialog closes and the program starts with administrator rights.

### Recent Items

The Recent tab keeps your last 20 opened items, newest first, and the same item is never listed twice. Use **Clear History** to empty the list after confirming. In Absolute Files you can also open the context menu of a recent file and choose **Remove from Recent** to drop a single entry.

### Restore Folders After Restart (Absolute Folders)

At the bottom of Absolute Folders is the check box **Remember and open folders automatically on restart**. When it is on, the folders you save or open are remembered, and after you restart Windows, NVDA reopens them for you a few seconds after it starts, one after another.

When the check box is on, a list of the remembered folders is shown below it. To take one out, select it and press **Delete** (or use its context menu and choose **Delete**), then confirm.

**Example:**

1. Open Absolute Folders and turn on **Remember and open folders automatically on restart**.
2. Open the folders you work in during the day.
3. Restart your computer.
4. After NVDA has started, your folders open again by themselves.

Folders are reopened only after a real restart of the computer, not each time NVDA is restarted. Removing a saved folder from your list also removes it from this list.

### Open Explorer Maximized (Absolute Folders)

The check box **Open Explorer maximized** (Alt+M) makes each Explorer window that the add-on opens fill the screen, and NVDA says "maximized" when this happens. It is on by default. If the xPlorer add-on is also running, the add-on follows the maximize setting of xPlorer instead.

### Your Data Is Kept Safe

Your saved lists and settings are stored in your NVDA configuration folder, inside *ChaiChaimee\AbsoluteFileAndFolder*. If you used an earlier version of the add-on, your saved files and folders are carried over automatically the first time the new version starts. The old copy is deleted only after the new copy has been checked, so your lists are never lost during the move.

## Support Me

If this tool has made your life easier, consider fueling the next update with a small donation.

[![Support me](https://img.shields.io/badge/Donate-Support%20Me-blue?style=for-the-badge&logo=stripe)](https://buy.stripe.com/dRm9AU1xQ3Ds22N6VK1VK01)

Your support means the world. Let's build something great together

© 2026 Chai Chaimee NVDA Add-on Released under GNU GPL
