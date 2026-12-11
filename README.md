# Soar — Project Management for Google Workspace

**Soar** is a lightweight, Google-native project management system built on **Google Apps Script** and **Google Sheets**. It provides project tracking, task management, subtasks, task comments with mentions, meeting agendas with sharing, team-supervisor views, calendar views, a personal To-Do list, configurable email notifications, and an optional in-app SOAR AI Assistant—all without a custom server or external database.

**Perfect for**: Small to mid-sized teams already using Google Workspace who want project management without complex setup or external infrastructure.

---

## Table of Contents

1. [Quick Start](#quick-start)
2. [SOAR Tutorial and UI Playbook](#soar-tutorial-and-ui-playbook)
3. [Features](#features)
4. [Architecture](#architecture)
5. [Data Model](#data-model)
6. [Configuration](#configuration)
7. [API Reference](#api-reference)
8. [Development](#development)
9. [Troubleshooting](#troubleshooting)

---

## Quick Start

### Prerequisites

- Google account with Apps Script access (part of Google Workspace)
- Permission to create a new Google Sheet
- Permission to deploy Apps Script web apps
- Optional, only for the in-app AI Assistant: a Gemini API key saved in Script Properties as `GEMINI_API_KEY`

### Deployment (5 minutes)

1. **Create a new Google Sheet**
   - Go to [sheets.google.com](https://sheets.google.com)
   - Click **New** → **Blank spreadsheet**
   - Name it `Soar` (or your preferred name)
   - Keep this spreadsheet as the active spreadsheet for the Apps Script project.

2. **Create the data structure**
   - Create 9 sheet tabs with these exact names (right-click a sheet tab → **Insert sheet**):
     - `Users`
     - `Projects`
     - `Tasks`
     - `Subtasks`
     - `Comments`
     - `Assignments`
     - `Agendas`
     - `Sharing`
     - `Sessions`
   - Add the exact header rows shown in [Spreadsheet Setup](#spreadsheet-setup). Column names must match exactly.

3. **Create Apps Script project**
   - In your Google Sheet, go to **Extensions** → **Apps Script**.
   - A new Apps Script project will open.
   - Delete any default content in `Code.gs`.

4. **Add the source code**
   - Create Apps Script script files (`.gs`) for each `.js` file in this repository, and paste the content into them:
     - [Utilities.js](Utilities.js)
     - [DataStore.js](DataStore.js)
     - [Users.js](Users.js)
     - [Projects.js](Projects.js)
     - [Tasks.js](Tasks.js)
     - [Subtasks.js](Subtasks.js)
     - [Comments.js](Comments.js)
     - [Agendas.js](Agendas.js)
     - [Notifications.js](Notifications.js)
     - [Settings.js](Settings.js)
     - [Bootstrap.js](Bootstrap.js)
     - [Chat.js](Chat.js)
     - [Token.js](Token.js)
     - [Code.js](Code.js) — paste this into the existing `Code.gs` file if you did not create a separate `Code` script file.
   - Create Apps Script HTML files for:
     - [Index.html](Index.html)
     - [App.js.html](App.js.html)
     - [Tutorial.html](Tutorial.html)
   - Update `appsscript.json` with the manifest in [Configuration](#configuration).

5. **Optional: configure the SOAR AI Assistant**
   - In Apps Script, open **Project Settings** → **Script Properties**.
   - Add a property named `GEMINI_API_KEY` with your Gemini API key.
   - If this property is missing, the red chat bubble still appears, but assistant requests return: `AI Assistant is not configured (Missing API Key).`
   - To enable the support ticketing GitHub integration, add a property named `GITHUB_PAT` with a GitHub Personal Access Token that has write access to issues on the `nathanwiggins/soar` repository.
   - Alternatively, open `Token.js` in the Apps Script editor, replace `YOUR_GITHUB_PAT_HERE` with the token, and run `setGithubPat` once to save it as the `GITHUB_PAT` Script Property. The token only needs to live in Script Properties, so the placeholder can be restored afterward; `clasp push` will reset `Token.js` to the placeholder anyway. Running `setGithubPat` with the placeholder still in place throws an error and leaves any existing `GITHUB_PAT` untouched.

6. **Deploy as web app**
   - Click **Deploy** → **New deployment**.
   - Type: select **Web app**.
   - Execute as: **User accessing the web app** (matches `executeAs: USER_ACCESSING` in the manifest).
   - Who has access: **Anyone** (matches `access: ANYONE` in the manifest).
   - Click **Deploy** and authorize requested scopes.
   - Open the deployment URL.

7. **Initialize your account**
   - On first load, SOAR checks whether the signed-in Google email exists in the `Users` tab.
   - If not, the **Create Account** modal appears.
   - Your **Email** field is prefilled and disabled.
   - Enter **Name** and optionally choose **Manager (Optional)** from existing users.
   - Click **Create Account**.

### First Steps in the App

- **Create a project**: On **Project Board**, click **New Project**, fill **Project Title**, optional **Due Date**, **Status**, **Color Scheme**, and optional **Description**, then click **Create Project**.
- **Create a task**: Inside a project column, click **+ Add Task** (not “New Task”), fill the **Add Task** modal, select at least one user under **Assigned To**, then click **Create Task**.
- **Update a task quickly**: Use the status pill/dropdown on a task card to choose `Not Started`, `Upcoming`, `Review`, `In Progress`, `Ongoing`, `On Hold`, `Cancelled`, `Closeout`, or `Complete`.
- **Open details**: Click a project title to open **Project Details**. Click a task card to open **Task Details**.
- **Comment on tasks**: Click the speech-bubble icon on a task card to open **Comments**, type in **Write a comment...**, optionally use `@` mentions, then click **Post Comment**.
- **Create an agenda**: Go to **Meeting Agendas**, click **New Agenda**. The agenda editor opens right away with no sessions. Click **New Session** and choose blank or copy-from-previous, add headers/items/tasks, optionally click **Share**, then click **Save Session**.
- **Customize**: Open the user menu at the lower-left, then use **Profile**, **Settings**, or **Dark Mode**.

---

## SOAR Tutorial and UI Playbook

This section is written as a practical, non-technical guide. It uses the exact in-app names for tabs, buttons, fields, modals, and actions so it can be safely used as context for an AI Assistant.

### Main Layout

SOAR has a left sidebar, a top header, a main work area, a lower-left user menu, and a lower-right chat bubble.

Pop-up windows (modals) such as **Task Details**, **Project Details**, **Comments**, **Settings**, **My Profile**, and the agenda editor only close with their own **Close**, **Cancel**, or **X** buttons. Clicking the dimmed area outside a modal does nothing, so unsaved work isn't lost by an accidental click.

#### Left sidebar tabs

- **Project Board**: The default work board. Shows project columns and task cards.
- **Supervisor Tools**: Only available to users who have direct reports. Shows selected direct reports' assigned work, with an **Active / Completed** toggle to switch between open tasks and completed (past) assignments.
- **Calendar**: Month view of project due dates and task due dates, with an optional multi-month scroll view.
- **Completed Tasks**: Completed tasks assigned to the current user.
- **Completed Projects**: Projects that have been marked complete, with their tasks, so finished work can be reviewed later.
- **Meeting Agendas**: Agenda cards under **My Agendas** and **Shared With Me**.

#### Top header actions

- On **Project Board**, the header has a **Show Completed / Hide Completed** button (to show or hide completed tasks at the bottom of each column, per user), a **Hide/Show Projects** button (to hide or reveal individual project columns, per user), and a **New Project** red button.
- On **Meeting Agendas**, the primary red button is **New Agenda**.
- On **Supervisor Tools**, the header has an **Active / Completed** toggle and a team-member selector whose default text is **Select team members**.
- On **Calendar**, the header has previous-month and next-month arrow buttons (month view only), a **Today** button, the current month label (month view only), a **Month / Multi-month** toggle, and a **Hide/Show Projects** button (to hide or reveal whole projects on the calendar, per user).
- The **To-Do** button (checkmark icon with "To-Do" label) is always visible in the top header and opens the **To-Do List** sidebar on the right side.

#### To-Do List sidebar

The **To-Do List** is a personal checklist stored per user in Script Properties. It is opened by clicking the **To-Do** button in the top header and appears as a panel on the right side of the screen.

- **Adding plain text items**: type in the input field at the bottom of the panel and press Enter or the **+** button.
- **Adding linked items**: open the **Project Details**, **Task Details**, or task's subtask list, then click **Add to To-Do**. Linked items sync their completion state with the original entity — checking one off in either location completes it globally:
  - Checking off a linked **project** completes it, the same as **Complete Project**. Only the project creator can do this; for anyone else the check is undone and an error message appears.
  - Checking off a linked **task** sets its status to **Complete**.
  - Checking off a linked **subtask** sets its status to **Complete**.
  - Unchecking a linked item reopens a project to **In Progress**, and resets a task to **Not Started** or a subtask to **Incomplete**.
- **Removing an item**: hover the row and click the trash icon.
- **Clearing the list**: click the reset icon in the sidebar header, then confirm. This removes all items without changing the originals.
- Completed items remain in the list with a strikethrough until explicitly removed or the list is reset.
- Every change (adding, checking off, removing, clearing, reordering) shows up instantly and saves in the background, one request at a time, so quick successive changes never overwrite each other. If a save fails, the change is undone and an error toast appears; for a linked item, the original project, task, or subtask status is restored too.
- A linked item whose project, task, or subtask has since been deleted can still be checked off; only the To-Do item changes.

#### Lower-left user menu

Click your name/avatar at the bottom of the sidebar to open:

- **Profile**: Opens **My Profile**.
- **Settings**: Opens **Settings**.
- **Dark Mode**: Toggles dark mode. The menu displays `On` or `Off`.

#### Lower-right SOAR Assistant

- Click the red circular message button to open **SOAR Assistant**.
- Type in the **Ask a question...** box and submit with the paper-plane button.
- The chat window can be repositioned by dragging its header bar.
- The assistant sends up to 10 recent messages of history plus a small current-page context (active tab and whether the user has direct reports) to `askGeminiAssistant()`.
- Assistant responses are rendered as formatted markdown.
- A privacy disclaimer is displayed at the bottom of the chat: messages are processed by the Gemini API, data may be used to train Google's AI models, and users should not share private or sensitive information.
- The assistant needs Script Property `GEMINI_API_KEY`; otherwise, it responds with a configuration error.
- **Support ticket logging**: If the user describes a bug, the assistant first attempts to troubleshoot. If the issue persists, it asks for confirmation before logging. Once confirmed, the ticket is logged to the `Issues` sheet and a GitHub issue is created immediately. A hidden marker in the AI response triggers server-side logging transparently — the user only sees the conversational confirmation.

### Onboarding: Create Account

When the signed-in Google user is not in the `Users` sheet, SOAR opens the **Create Account** modal.

Fields and controls:

- **Email**: Prefilled from the signed-in Google account and disabled.
- **Name**: Required; placeholder is **Enter your full name**.
- **Manager (Optional)**: Dropdown; default option is **No manager selected**.
- **Create Account**: Creates the user.

Important behavior:

- The manager dropdown only contains users already in SOAR.
- The app can automatically sync a Google profile photo URL into `Profile_Pic_Url` when possible.
- If the selected manager has notifications enabled, SOAR can notify them that the account was created.

### Project Board: Everyday Task and Project Work

The **Project Board** displays each visible project as a column. Within each column, task cards are sorted by priority and due date.

#### Visibility on Project Board

By default, a user sees:

- projects directly assigned to them,
- projects containing open tasks assigned to them (or, while completed tasks are shown, completed tasks assigned to them),
- projects they created, and
- **Public Projects** they are shared on (see [Public Projects and Task Claiming](#public-projects-and-task-claiming)).

Projects whose status is `Completed` are not shown on the **Project Board**; they move to the **Completed Projects** tab (see [Completed Projects](#completed-projects)).

Completed tasks stay on the **Project Board** in a green **Completed (n)** section at the bottom of their project column, below **+ Add Task**, sorted by completion time (most recent first). Each completed card shows a check icon, the struck-through task title, and the completion date/time. Click it to open **Task Details**, or click its undo arrow (**Mark as not complete**) to set it back to `Not Started` and return it to the active cards. Completed cards cannot be dragged. Use the **Show Completed / Hide Completed** button in the header to show or hide these sections; the choice is saved per user in `PropertiesService` (`showCompletedTasks`, shown by default). Completed tasks also appear in **Completed Tasks** for assigned users, and in the **Completed** view of **Supervisor Tools** for their supervisors. Completed tasks are kept for 30 days after completion before the daily cleanup removes them (see [Task Details](#task-details-editing-completing-deleting)).

Users can further control which projects appear on their board using the **Hide/Show Projects** button in the top header (to the left of **New Project**). Clicking it opens a dropdown listing every visible project that is not completed with a checkbox. Unchecking a project hides its column from the board; checking it restores it. Hidden projects still appear on the **Calendar**, since calendar visibility is controlled separately by its own **Hide/Show Projects** setting (see [Calendar](#calendar)). This preference is saved per user in `PropertiesService` and does not affect other users' boards.

#### Project columns

Each project column shows:

- a colored dot using the project's **Color Scheme**;
- the project title as a clickable button that opens **Project Details**;
- the project due date (when set), color-coded: yellow if due within 7 days, orange if due within 1 day, red if overdue;
- the number of visible tasks in that project;
- draggable task cards;
- a dashed **+ Add Task** button;
- a **Completed (n)** section with the project's completed tasks, when completed tasks are shown.

Projects can be reordered by dragging the project header area. Only the project creator can drag their own project column. The new order is saved per-user via `saveUserSortOrder()` and does not affect the order other users see.

#### Task cards

Each task card shows:

- status dropdown/pill with title **Update task status**;
- subtask count indicator (list-check icon and number) next to the status pill, shown only when the task has subtasks;
- a duplicate (copy icon) button that opens the same **Duplicate into** project menu as the **Duplicate Task** button in Task Details, then creates an independent copy of the task in the chosen project via `duplicateTask(taskId, targetProjectId)`;
- speech-bubble comments button with the number of unresolved comments;
- task title;
- assignee avatars or initials;
- priority icon/label when priority is set;
- due date when set, color-coded: yellow if due within 7 days, orange if due within 1 day, red if overdue (gray for completed tasks).

Task cards can be dragged between project columns. Only the task creator can drag a task. Moving a task to a different project additionally requires the user to be the creator of both the source and target project. When dragging over an unauthorized project, a red "Not authorized to move here" banner appears; authorized targets show a blue "Move to: [Project]" banner. Cross-project moves persist the task's new `Project_ID` via `moveTaskToProject()`, and the user's task order is saved per-user via `saveUserSortOrder()`. Press **Cmd/Ctrl+Z** to undo the last cross-project move. Moving an unclaimed task out of a Public Project automatically assigns the moving creator to it, since only they are permitted to move it out in the first place; the assignment appears on the card immediately so the task stays visible. If the server rejects a move (or an undo), the task is moved back to where it was and an error toast appears. If the sort order cannot be saved, a toast warns that it may revert on other devices.

A task that was just created, duplicated, or edited shows **Syncing...** next to its title until the server confirms it. You can still click it to open **Task Details**; actions that change the task wait until syncing finishes (see [Task Details](#task-details-editing-completing-deleting)).

Hover a task card and press **Cmd/Ctrl+C** to copy it, then press **Cmd/Ctrl+V** to paste a duplicate. The same shortcut works while **Task Details** is open, copying/pasting the task currently shown in the modal. Both shortcuts are ignored while typing in a text field. Duplicates appear immediately (marked **Syncing...**) along with their assignees and subtasks; if the server rejects the copy, it is removed and an error toast appears. A brand-new task that is still syncing cannot be duplicated until it finishes saving.

Hover a task card (active or completed) and press **Delete** or **Backspace** to delete it. The same shortcut works while **Task Details** is open (but not while editing it). Only the task creator can delete a task; anyone else sees a toast saying so. SOAR always asks for confirmation first. The shortcut is ignored while typing in a text field and while another modal is open. Projects cannot be deleted with the keyboard. See **Delete Task** under [Task Details](#task-details-editing-completing-deleting) for how undo works.

### Creating a Project

1. Go to **Project Board**.
2. Click **New Project** in the top header.
3. The **New Project** modal opens.
4. Complete fields:
   - **Project Title**: required; placeholder **Enter project title**.
   - **Due Date**: optional date picker.
   - **Status**: `Not Started`, `In Progress`, or `Delayed`. A project can only be marked `Completed` later with **Complete Project**.
   - **Color Scheme**: `SUU Red (Default)`, `Sunset Orange`, `Amber Gold`, `Emerald Green`, `Ocean Teal`, `Sky Blue`, `Deep Indigo`, `Soft Violet`, `Rose Pink`, or `Pearl White`.
   - **Description**: optional; placeholder **Describe the project**.
   - **Public Project**: optional toggle. When on, a share picker (type a name or email) lets you pick which users the project is shared with. See [Public Projects and Task Claiming](#public-projects-and-task-claiming).
5. Click **Create Project**. To exit without saving, click **Cancel** or the **X** icon.

What SOAR records:

- `Project_ID` generated as `P-00000001`, etc.
- `Project_Title`, `Description`, `Status`, `Created_Date`, `Due_Date`, `Creator_ID`, `Color_Scheme`, and `Is_Public`.
- An assignment row assigning the project to the creator.
- One `Project_Shares` row per shared user, when **Public Project** is on.

### Editing or Deleting a Project

1. On **Project Board**, click a project title.
2. The **Project Details** modal opens.
3. Click **Edit Project**.
4. Edit fields:
   - **Project Title**
   - **Date Due**
   - **Status**: `Not Started`, `In Progress`, or `Delayed`. `Completed` isn't offered here; use **Complete Project** and **Reopen Project** instead. For a completed project, the field shows `Completed` and is locked.
   - **Color Scheme**
   - **Created By** (display-only)
   - **Description**
   - **Public Project**: toggle plus share picker, same as at creation.
5. Click **Save Changes**.

Other buttons:

- **Complete Project**: Only visible to the project creator, and not while editing. After a confirmation, sets the project status to `Completed` via `setProjectCompletion()`, closes the modal, and moves the project off the **Project Board** to **Completed Projects**. The project's tasks are kept, and tasks in a completed project are never removed by the daily cleanup.
- **Reopen Project**: Shown in place of **Complete Project** when the project is already completed. Sets the status to `In Progress` and returns the project to the **Project Board**.
- **Delete Project**: Deletes the project row, tasks in that project, assignment rows for those deleted tasks, and any `Project_Shares` rows for the project. It does not currently remove the project creator assignment row from `Assignments`. When the project is not completed, the confirmation suggests using **Complete Project** instead to keep its tasks.
- **Cancel**: Cancels edit mode.
- **Close**: Closes the modal when not editing.

Turning **Public Project** off is blocked with an error if the project still has unclaimed tasks — assign or claim them first, then try again.

### Creating a Task

1. On **Project Board**, find the target project column.
2. Click **+ Add Task** at the bottom of that project column.
3. The **Add Task** modal opens and shows `Project: {Project_Title}` below the heading. When **Add Task** is opened from an agenda item instead, it also shows a **Project** dropdown with a **+ New project...** option (see **Creating a task from an agenda item** under **Meeting Agendas**).
4. Complete fields:
   - **Task Title**: required; placeholder **Enter task title**.
   - **Due Date**: optional date picker.
   - **Priority**: optional button selection: `High`, `Medium`, or `Low`.
   - **Repeats**: optional button selection: `None`, `Daily`, `Weekly`, `Monthly`, or `Yearly`. Choosing anything but `None` reveals an **Every** interval number (e.g. every 2 weeks) and an optional **Ends on** date, and requires a due date.
   - **Assigned To**: required by backend validation; opens a checkbox dropdown of assignable users. Not shown for tasks created in a **Public Project** — those tasks always start unclaimed (see [Public Projects and Task Claiming](#public-projects-and-task-claiming)).
   - **Description**: optional; placeholder **Describe the task**.
   - **Subtasks**: optional; type into **Type a subtask and press enter...** and press Enter or click **Add**.
5. Click **Create Task**. To exit without saving, click **Cancel** or the **X** icon.

Important behavior:

- New tasks always start with status `Not Started`.
- The current user may assign tasks only to themselves and users in their reporting tree (direct and indirect reports). Existing assignees can remain during edits even if they are outside the current assignable set.
- At least one assignee is required when creating or updating a task in a private project. Tasks in a **Public Project** are the exception — they can have zero assignees (unclaimed) and only ever get an assignee via claiming, never via direct assignment.
- Creating a task can send **Task assignments** notifications to selected assignees, depending on each recipient's settings. Claiming a task does not send a notification.

### Public Projects and Task Claiming

A project can be marked **Public** when it is created or edited, with a list of specific users it is shared with.

- **Visibility**: any user shared on a public project can see the project and its **unclaimed** tasks (tasks with no assignee) on the **Project Board**. The project creator can always see every task in a public project, claimed or not.
- **Claiming**: a shared user clicks **Claim** on an unclaimed task to become its sole assignee. Once claimed, the task is hidden from every other shared user — only the claimer and the project creator can still see it.
- **Unclaiming**: the claimer, or the project creator, can click **Unclaim Task** in **Task Details** to remove the assignee and return the task to the shared pool for everyone.
- **No direct assignment**: unlike private-project tasks, public-project tasks never go through the **Assigned To** picker — claiming is the only way a task gets an assignee.
- **Toggling back to private**: blocked while any task in the project is still unclaimed.

This is a visibility convenience, not an access-control boundary — like the rest of SOAR's visibility rules, it is enforced by the client filtering a dataset the server already returned in full.

### Task Details: Editing, Completing, Deleting

Click a task card to open **Task Details**.

Controls and fields:

- **Edit Task**: enables editing.
- **Task Name**: task title.
- **Description**
- **Subtasks**: checkboxes (always clickable to toggle complete/incomplete), editable titles in edit mode, drag handles in edit mode, and delete controls.
- **Task Status**: `Not Started`, `Upcoming`, `Review`, `In Progress`, `Ongoing`, `On Hold`, `Cancelled`, `Closeout`, or `Complete`.
- **Associated Project**: project dropdown available while editing.
- **Priority**: dropdown with `None`, `High`, `Medium`, `Low`.
- **Repeats**: dropdown with `None`, `Daily`, `Weekly`, `Monthly`, `Yearly`. Choosing anything but `None` reveals an **Every** interval number and an optional **Ends on** date, and requires a due date. Setting it back to `None` turns recurrence off.
- **Date Created**: display-only.
- **Date Due**: editable date picker in edit mode.
- **Completed By** and **Completed At**: only visible and populated when the task status is `Complete`.
- **Assigned To**: assignee dropdown plus selected assignee rows.

Footer buttons:

- **Complete Task**: sets the task status to `Complete`, records `Completed_By`, and records `Completed_At`.
- **Complete**: displayed in the same button position when the task is already complete.
- **Delete Task**: after a confirmation, deletes the task and related assignments. Only visible to the task creator. The task disappears right away and a toast says **Task deleted — press Cmd/Ctrl+Z to undo.** For 6 seconds, **Cmd/Ctrl+Z** restores it; after that the delete is sent to the server. SOAR also tries to send pending deletes when the page is closed, but a delete made just before closing may not be saved, and the task will come back. If the server rejects the delete, the task is restored and an error toast appears. The **Delete**/**Backspace** keyboard shortcut uses the same flow.
- **Duplicate Task**: opens a **Duplicate into** menu listing the current project (labeled **This project**) followed by every other project visible to you, sorted by title. Picking a project creates an independent copy of the task, including its assignees and subtasks, in that project via `duplicateTask(taskId, targetProjectId)`. You do not need to own the target project. A copy in the same project keeps the original due date; a copy in a different project starts with no due date so you can set one that fits that project. When copying into a different project, only assignees you are allowed to assign (yourself and your reporting chain) are kept; if none remain, you become the assignee. Public Projects are labeled **Public** in the menu.
- **Save Changes**: saves edits. Changes, including newly added subtasks, appear immediately and the modal stays open; if the save fails, everything reverts and an error toast appears.
- **Cancel**: cancels edit mode.
- **Close**: closes the modal when not editing. You can close it while a save is still syncing.

While the task is syncing, **Edit Task** reads **Syncing...** and **Edit Task**, **Complete Task**, **Delete Task**, **Claim Task**, and **Unclaim Task** are disabled until the server confirms. For a brand-new task that has not finished saving, **Add Comment**, **Add to To-Do**, and **Duplicate Task** are also disabled, and its subtasks cannot be checked off yet; once it saves, the modal switches to the saved task automatically. If creating the task fails, the modal closes.

Completed-task behavior:

- Completed tasks assigned to you appear in **Completed Tasks**.
- Completed tasks stay at the bottom of their project column on the **Project Board** (see [Visibility on Project Board](#visibility-on-project-board)).
- `purgeCompletedTasksPastDue()` removes completed tasks 30 days after their `Completed_At` time (or, for older tasks without `Completed_At`, once their due date has passed). Tasks in a completed project are never removed, so the project's history stays available in **Completed Projects**.
- Assignees and the task creator can receive task-completion notifications, excluding whoever completed the task.

### Subtasks

Subtasks belong to tasks and have their own IDs (`S-00000001`, etc.).

In **Add Task**:

- Use the **Subtasks** input with placeholder **Type a subtask and press enter...**.
- Press Enter or click **Add** to stage a subtask before clicking **Create Task**.

In **Task Details**:

- Click **Edit Task** to edit subtask titles, add new subtasks, delete subtasks, or drag to reorder subtasks.
- A subtask checkbox toggles status between `Incomplete` and `Complete`.
- Deleting or reordering a subtask takes effect immediately. If the server rejects the change, the subtask is restored (or the previous order comes back) and an error toast appears. The same happens if a checkbox change fails.

### Recurring Tasks

Any task can be set to repeat using the **Repeats** field in **Add Task** or **Task Details**: `None`, `Daily`, `Weekly`, `Monthly`, or `Yearly`, with a custom **Every** interval (e.g. every 2 weeks) and an optional **Ends on** date. A due date is required to enable recurrence.

How it actually advances:

- Generation is due-date based, not completion based. Once a recurring task's due date arrives, SOAR automatically creates the next occurrence: due date advanced by the interval, status reset to `Not Started`, and assignees and subtasks copied over (subtasks reset to incomplete).
- The original task's **Repeats** setting is cleared once it spawns its successor, so it won't create duplicates — only the newest occurrence in the series keeps recurring.
- If an **Ends on** date is set and the next occurrence would fall after it, the series stops instead of creating a new task.
- This depends on the daily time-driven trigger for `runDailyTriggers()`, which calls `processRecurringTasks()` — see [Time-Driven Triggers](#time-driven-triggers).

### Comments and Mentions

Comments are currently task comments. Despite legacy data-model support for `Topic_Type`, the active UI/backend flow validates comments against tasks and writes `Topic_Type = Task`.

How to comment:

1. On a task card, click the speech-bubble comments icon.
2. The **Comments** modal opens.
3. Type in **Write a comment...**.
4. Type `@` to show mention suggestions. Suggestions use handles derived from each user's email local-part, or a sanitized display-name fallback.
5. Click **Post Comment**.

Comment controls:

- **Resolve**: marks the comment resolved; resolved comments no longer appear in the active comments list.
- **Delete**: permanently deletes the comment row.

Comments also display read-only inside the **Task Details** modal, between the **Description** and **Subtasks** sections, showing each comment's author, timestamp, and content (newest first, unresolved only). An **Add Comment** button there opens the same **Comments** modal used from the task card to post a new comment.

Mention behavior:

- Mentions are recognized with handles like `@first.last` or `@jane`, not display names with spaces.
- Mention notifications use the **Comments and mentions** notification preference.

### Supervisor Tools

**Supervisor Tools** is visible only if the current user has direct reports in the `Users` sheet (`Manager_ID` points to the current user's `User_ID`).

How it works:

1. Click **Supervisor Tools** in the sidebar.
2. Use the header selector, default text **Select team members**.
3. Check one or more direct reports.
4. With **Active** selected (the default), SOAR shows open tasks assigned to selected users and projects containing those tasks.
5. Click **Completed** in the header toggle to see the completed (past) assignments of the selected users.

Completed view:

- Shows a card for each completed task assigned to any selected user, sorted by completion time (most recent first; tasks without a `Completed_At` value fall back to their due date).
- Each card shows the task title, project, the selected team members assigned to it, the due date, and the completion date/time. Hovering the completion date shows who marked it complete.
- Click a card to open **Task Details**.
- If no team members are selected, SOAR displays **View completed assignments for individuals you supervise.** If the selected users have no completed tasks, SOAR displays **No completed assignments yet.**
- Leaving the **Supervisor Tools** tab resets the toggle to **Active**.

Notes:

- The selector lists direct reports, not the full indirect reporting tree.
- The board itself can still show tasks in project columns, and the **+ Add Task** button remains visible in the **Active** view.

### Calendar

The **Calendar** tab supports two view modes, toggled via the **Month / Multi-month** segmented control in the header. The selected mode is remembered across sessions.

**Month view** (default): displays a single month grid.

Header controls:

- left arrow: previous month;
- **Today**: return to the current month;
- month label: current displayed month and year;
- right arrow: next month.

**Multi-month view**: a continuous-scroll view spanning 16 months (3 months before the current month through 12 months ahead). Each month is displayed as its own grid block with a month-and-year label. The current month is marked with a **Current** badge.

Header controls:

- **Today**: smoothly scrolls back to the current month.

Users can control which projects appear on the calendar using the **Hide/Show Projects** button in the top header. Clicking it opens a dropdown listing every visible project with a checkbox. Unchecking a project hides its due-date entry and all of its tasks' due-date entries from the calendar; checking it restores them. This only hides whole projects — individual tasks cannot be hidden separately. This preference is saved per user in `PropertiesService`, is completely independent of the **Hide/Show Projects** setting on the **Project Board** (a project can be hidden on one view and shown on the other), and does not affect other users' calendars.

Calendar entries (both views):

- Project due dates appear as **Project Due:** entries with a folder icon.
- Task due dates appear as task-title entries.
- Drag and drop both task entries and project-due entries onto another day cell to immediately update their due dates. Only the project creator can drag their own tasks and projects. In multi-month view, the page auto-scrolls while dragging near the top or bottom edge.
- While dragging, the hovered day cell shows a "Move [type] to [date]" tooltip so you can confirm the target before dropping.
- Press **Cmd/Ctrl+Z** to undo the last calendar date change.
- Click a project-due entry to open **Project Details**.
- Click a task entry to open **Task Details**.

### Completed Tasks

The **Completed Tasks** tab shows completed tasks assigned to the current user.

- If there are none, SOAR displays **No completed tasks yet.** and **Completed tasks will appear here automatically.**
- Each completed task card shows task title, project title, a `Completed` badge, due date, and **Delete Permanently** (task creator only).
- Click a card to open **Task Details**.
- Click **Delete Permanently** to delete the completed task and related assignments. Only the task creator sees this button.

### Completed Projects

The **Completed Projects** tab lists projects whose status is `Completed`, sorted by title. A completed project is listed for its creator, for anyone who has a task in it, and for users it is shared with as a **Public Project**.

- If there are none, SOAR displays **No completed projects yet.** and **When a project is marked complete, it moves here with its tasks so you can look back at it.**
- Each card shows the project color dot and title (click it to open **Project Details**), a `Completed` badge, the project due date, and **X of Y tasks complete**.
- Below that is the list of the project's tasks: completed tasks show a green check, a struck-through title, and the completion date/time; tasks that were not completed show their status and are listed first. The creator sees every task in the project; other users see the tasks they could see on the board. Click a task to open **Task Details**.
- The project creator sees a **Reopen Project** button, which sets the status back to `In Progress` and returns the project to the **Project Board**.

To complete a project, open **Project Details** and click **Complete Project** (see [Editing or Deleting a Project](#editing-or-deleting-a-project)).

### Meeting Agendas

The **Meeting Agendas** tab has two sections:

- **My Agendas**: agendas created by the current user.
- **Shared With Me**: agendas shared with the current user.

Agenda cards display:

- Section count badge (from the latest session).
- Title.
- Description (if set).
- Creator and shared-user avatars.
- Latest session date (or "No sessions yet" if no sessions exist).

Each agenda is a recurring **template**. Every time the team meets, the agenda creator adds a new **session** to the agenda. Sessions are date-stamped meeting instances that hold the actual agenda content (headers, items, linked tasks). Past sessions are read-only and browsable via the **← Older** / **Newer →** navigation bar at the top of the editor.

Creating an agenda:

1. Go to **Meeting Agendas**.
2. Click **New Agenda**. The **New Meeting Agenda** modal opens.
3. Enter a **Title** (required) and optional **Description**, then click **Create Agenda**.
4. SOAR opens the editor immediately while the agenda is created in the background. No sessions exist yet. **Save Session** reads **Syncing...** until the agenda finishes saving (usually a second or two); if creation fails, the editor closes and an error toast appears.
6. Click **New Session** (visible to the agenda creator) and choose **Blank** or **Copy from previous session**.
7. Set the date shown in the session navigation bar.
8. Click **+ Add Header** to create a section.
9. Inside a section:
   - click **+ Text Item** to add a free-text agenda item;
   - use **+ Link Task** dropdown to embed a task from a visible project;
   - linked task cards display the task title, status badge, the task's project (a small color dot and project name next to the status badge; hover for the full name if it's cut off), assignee avatars, priority, and due date;
   - click **View** on a linked task (visible on hover) to open **Task Details**.
   - hover a non-empty text item and click the **+** (square-plus) icon to create a task from it (see **Creating a task from an agenda item** below).
10. Drag agenda items by their grip handle to reorder them within a section, or drop them into a different section (header) to move them there. While you drag, empty sections show a dashed drop zone. To rearrange the sections themselves, drag a header by the grip handle to the left of its title; its items move with it. Headers and items in past (read-only) sessions can't be dragged. Click **Save Session** to keep the new arrangement.
11. Click **Save Session**.

Creating a task from an agenda item:

1. In the current (editable) session, hover a text item that has text and click the **+** (square-plus) icon. Past sessions don't show it.
2. The **Add Task** form opens above the agenda. The first non-empty line of the item becomes the **Task Title**, and any remaining lines become the **Description**. Both can be edited.
3. Choose where the task goes from the **Project** dropdown, which lists every project you can see, sorted by title, with Public Projects labeled **(Public)**. Choose **+ New project...** to open the full **New Project** form; after you click **Create Project**, you return to **Add Task** with the new project selected.
4. Fill in the remaining fields as usual and click **Create Task**.
5. The text item stays where it is, and a linked task card for the new task appears right below it. The task is created immediately. The linked card is part of the agenda, so it is kept when you click **Save Session**, like any other edit. **Save Session** reads **Syncing...** until the new task (and any new project) has finished saving. If creating the task fails, the linked card is removed and an error message appears.

Opening and editing together:

- Every time you open an agenda, SOAR loads the latest version from the server. A short **Loading the latest version...** window appears first, so you always start from what was most recently saved. If you reopen an agenda while your own save is still finishing, SOAR waits for that save before loading.
- If the agenda was deleted or you no longer have access, SOAR tells you and removes it from your list.
- Several people can have the same agenda open at once. When you click **Save Session**, SOAR compares your edits with anything someone else saved since you opened it and merges the two:
  - Changes to different headers or items, and new headers or items from either person, are all kept.
  - Items moved between headers by one person stay moved.
  - If only one person rearranged the headers or the items within a header, that new order is kept. If you both rearranged the same list, your order is kept.
  - If you both edited the same text item, both versions are kept, with theirs placed right after yours.
  - If you both changed the same header title, agenda title, description, or session date, your version is kept.
  - If one person deleted an item or header that the other edited, it is kept, so no one's edits are lost. Items left without a header go into a **Recovered items** header.
  - Sharing changes from both people are combined: anyone either of you added gets access, and anyone either of you removed loses it.
- After a merge, a message tells you that someone else's changes were combined with yours and lists any overlapping edits. Reopen the agenda to see the merged result.

Navigating sessions:

- The session navigation bar shows **Session N of M · [date]**.
- Click **← Older** to browse earlier sessions (right → older).
- Click **Newer →** to return to more recent sessions.
- Only the **latest** session (index 0) is editable. All past sessions are read-only.

Managing sessions:

- **New Session** button (owner only): creates a new session, either blank or pre-filled from the previous session's content. The new session date defaults to today.
- **Delete Session** button (owner only): deletes the currently viewed session. The agenda creator can delete any session, including the last one.
- Deleting an agenda deletes all its sessions.

Sharing an agenda:

1. In the agenda editor, click **Share**.
2. The **Share Agenda** pop-up opens.
3. Use **Add people (Type name or email)...** to search users.
4. Click a suggestion to add access.
5. The creator appears as `{Name} (You)` and cannot be removed from their own agenda.
6. Click the **X** beside a shared user to **Remove access**.
7. Click **Save Session** to persist content and sharing changes.

Sharing behavior:

- Sharing rows are stored in the `Sharing` tab.
- New shares can trigger **Agenda shares** email notifications.
- Shared agendas appear in the recipient's **Shared With Me** section.

### Profile, Settings, and Dark Mode

#### My Profile

Open the lower-left user menu and click **Profile**.

- The modal title is **My Profile**.
- It shows avatar/profile image, **Name**, and **Email**.
- **Email** is always read-only and reflects the signed-in Google account. It cannot be changed.
- Click **Edit Profile** to edit the display name.
- Click **Save Changes** to persist the display name and refresh profile-photo URL if needed.
- Click **Cancel** while editing, or **Close** when not editing.

#### Settings

Open the lower-left user menu and click **Settings**.

**Font Size** controls:

- **Decrease** button reduces font scale by 5%.
- Range slider supports 85% to 130% in 5% increments.
- **Increase** button increases font scale by 5%.
- Label shows the percent and a friendly label such as `Smaller`, `Default`, or `Larger`.

**Notifications** toggles:

- **Task assignments**
- **Task completion** (notifies assignees and the task creator when a task is completed, excluding whoever completed it)
- **Comments and mentions**
- **Due-date reminders**
- **Weekly digest**
- **Agenda shares**
- **Support ticket follow-up**

Footer buttons:

- **Cancel** closes without saving the modal state.
- **Save Settings** persists notification and font-size settings.

#### Dark Mode

- Open the lower-left user menu.
- Click **Dark Mode** to toggle between light and dark UI.
- The current menu status displays `On` or `Off`.
- Dark mode is a local UI state in the current browser session; user settings persistence is used for font size and notifications.

---

## Features

### Project Management

✅ **Create & Track Projects**
- Required title plus optional description and due date.
- Status options: `Not Started`, `In Progress`, `Completed`, `Delayed`. `Completed` is set only with **Complete Project**, not from the New Project or Edit Project forms.
- Project color schemes: `suu_red` (default), `sunset_orange`, `amber_gold`, `emerald_green`, `ocean_teal`, `sky_blue`, `deep_indigo`, `soft_violet`, `rose_pink`, `pearl_white` — 10 curated options.
- Auto-populated creation date and creator tracking.
- Project creator is automatically assigned to the project.
- Project columns can be reordered on the board.
- **Complete Project** moves a finished project to **Completed Projects** with its tasks kept; **Reopen Project** brings it back.
- Optional **Public Project** toggle with a share picker; shared users can claim unassigned tasks, and claiming hides a task from everyone but the claimer and the creator. See [Public Projects and Task Claiming](#public-projects-and-task-claiming).

✅ **Organize Work with Tasks**
- Create tasks inside projects with the **+ Add Task** button.
- Task status options: `Not Started`, `Upcoming`, `Review`, `In Progress`, `Ongoing`, `On Hold`, `Cancelled`, `Closeout`, `Complete`.
- New tasks always begin as `Not Started`.
- Set optional priority: `High`, `Medium`, `Low`, or no priority.
- Due date management with visual indicators and due-tomorrow emphasis.
- Multiple assignees per task; at least one assignee is required by backend validation.
- Task cards can be dragged between projects.
- Auto-track completion timestamp and completing user when marked `Complete`.
- Completed tasks stay visible at the bottom of their project column (toggle with **Show Completed / Hide Completed**).
- Delete a hovered or open task with **Delete**/**Backspace**, with a few seconds to undo with **Cmd/Ctrl+Z**.

✅ **Subtasks**
- Add subtasks while creating a task or later from **Task Details**.
- Toggle each subtask between `Incomplete` and `Complete`.
- Edit, delete, and reorder subtasks in task edit mode.

✅ **Recurring Tasks**
- Set **Repeats** to `Daily`, `Weekly`, `Monthly`, or `Yearly` when creating or editing a task, plus a custom interval (e.g. every 2 weeks) and an optional end date.
- Requires a due date — recurrence advances from it.
- Generation is due-date based, not completion based: once a recurring task's due date arrives, SOAR automatically creates the next occurrence with the due date advanced, status reset, and assignees/subtasks copied over. The original task stops recurring so it won't create duplicates.
- If an end date is set, the series stops generating new occurrences once the next due date would fall after it.
- Requires the daily time-driven trigger for `runDailyTriggers()`, which calls `processRecurringTasks()` (see [Time-Driven Triggers](#time-driven-triggers)).

### Meeting Agendas

✅ **Recurring Agenda Sessions**
- Create agendas from **Meeting Agendas** with **New Agenda**.
- Each agenda is a recurring template; add a new **session** each time the team meets.
- The latest session date and section count are shown on agenda cards.
- Navigate past sessions with **← Older** / **Newer →** controls; past sessions are read-only.
- Agenda creators can create a new session (blank or copied from the previous session), delete sessions, and edit the current session's content.
- Organize session content with headers; add free-text items with **+ Text Item**; embed task references with **+ Link Task**. Drag headers and items by their grip handles to rearrange them.
- Open linked tasks using **View**.
- Turn any text item into a task (in an existing or brand-new project) with the **+** icon; a linked task card is added below the text.
- Each time an agenda opens, it loads the latest saved version from the server.
- Simultaneous edits by different people are merged automatically when saving, with a notice describing any overlaps.

✅ **Secure Sharing**
- Share agendas with specific SOAR users through **Share** → **Share Agenda**.
- Recipients see agendas in **Shared With Me**.
- Opt-in email notifications are sent when a new agenda is shared.

### Collaboration

✅ **Task Comments & Mentions**
- Add comments to task cards.
- Type `@` to select mention suggestions.
- Resolve comments to hide them from the active list.
- Delete comments permanently.
- View comment timestamps and authorship.
- Comments also display read-only inside the Task Details modal, with an Add Comment button that opens the full Comments modal.

✅ **Smart Notifications**
1. **Task assignments**: users can be notified when assigned to a task.
2. **Comments and mentions**: users can be notified when mentioned in task comments.
3. **Task completion**: assignees and the task creator can be notified when a task is completed, excluding whoever completed it.
4. **Due-date reminders**: users can be alerted for open tasks due today or tomorrow.
5. **Weekly digest**: weekly summary of open assigned tasks.
6. **Agenda shares**: users can be notified when a teammate shares a meeting agenda.
7. **Account-created manager notice**: a manager can be notified when a report creates an account.

### User Management

✅ **Team Hierarchy**
- Onboard users with email, display name, and optional manager.
- Manager relationships use `Manager_ID`.
- Task assignment permissions allow self and reporting-tree users.
- Supervisor Tools visibility depends on direct reports.

✅ **User Profiles**
- Sync profile photos from Google account when possible.
- View email and edit display name in **My Profile**. The active backend identifies the user by signed-in Google email and does not persist profile email changes.
- Manage notification preferences per user.

### Personal To-Do List

✅ **To-Do List**
- Open from the **To-Do** button in the top header; appears as a right-side panel.
- Add plain text items from the input at the bottom of the panel.
- Add linked items (projects, tasks, subtasks) via **Add to To-Do** in their detail views.
- Checking off a linked item updates the original entity's status; unchecking reverses it.
- Changes appear instantly and are undone with an error toast if saving fails.
- Remove individual items with the trash icon (hover to reveal) or clear everything with the reset button.
- Completed items remain visible with a strikethrough until removed or the list is reset.
- Stored per user in Script Properties.

### Accessibility & Personalization

✅ **Dark/Light Mode**
- Toggle from the lower-left user menu using **Dark Mode**.
- Displays current state as `On` or `Off`.

✅ **Font Scaling**
- Adjust font size from 85% to 130% in 5% increments.
- Use **Decrease**, slider, or **Increase** in **Settings**.

✅ **Notification Control**
- Toggle each notification type in **Settings**.
- Stored per user by email in Script Properties.

### Views & Navigation

✅ **Project Board**
- Visual project columns with task cards.
- Drag-and-drop project reorder and task move.
- Status dropdown on each task card.
- Color-coded project card styling.
- Assignee avatars on task cards.
- Comment button and unresolved-comment count.

✅ **Supervisor Tools**
- Select direct reports and view their open assigned tasks grouped by project.

✅ **Calendar**
- Month view (default) and multi-month scroll view for project due dates and task due dates.
- Toggle between views with the Month / Multi-month control; preference is saved per browser.
- Click entries to open details.

✅ **Completed Tasks**
- Completed assigned tasks.
- Permanent deletion for completed tasks.

✅ **Completed Projects**
- Completed projects with their tasks and completion dates.
- **Reopen Project** for the project creator.

✅ **Detail Modals**
- **Task Details**: full task editing, subtask management, assignee picker, completion, deletion, read-only comment list with an Add Comment shortcut.
- **Project Details**: project fields, creator display, color scheme, edit, complete/reopen, and delete actions.
- **Add Task**: task creation form.
- **New Project**: project creation form.
- **Comments**: task comment form and active comment list.
- **My Profile**: account profile viewer/editor. The UI shows **Name** and **Email**; the current backend persists the name and profile-photo refresh, but does not change the login email.
- **Settings**: font size and notification preferences.

✅ **SOAR Assistant**
- Optional Gemini-backed chat assistant in the bottom-right corner.
- Uses `Tutorial.html` plus current tab/direct-report context.

---

## Architecture

### System Overview

```
┌─────────────────────────────────────────────────────────┐
│                 Browser (Client Layer)                  │
│  Vue 3 SPA                                              │
│  • Project board, supervisor tools, calendar, agendas   │
│  • Modals, forms, settings, comments, assistant chat    │
│  • State management for users, projects, tasks, etc.    │
│  • Data sync via global version hashing + local cache   │
└────────────────────┬────────────────────────────────────┘
                     │ google.script.run calls
┌────────────────────┴────────────────────────────────────┐
│         Google Apps Script V8 Runtime                   │
│                                                         │
│  Web App Layer                                          │
│  • Code.js → doGet(), include()                         │
│  • Bootstrap.js → getInitialPayload()                   │
│                                                         │
│  Business Logic Services                                │
│  • Users.js → User CRUD + profile updates               │
│  • Projects.js → Project lifecycle + ordering           │
│  • Tasks.js → Task operations + status/order changes    │
│  • Subtasks.js → Subtask CRUD + ordering                │
│  • Comments.js → Task comments + mention extraction     │
│  • Agendas.js → Agenda + session CRUD + sharing logic   │
│  • Notifications.js → email notification types          │
│  • Settings.js → User preference persistence            │
│  • Chat.js → Optional Gemini assistant bridge           │
│  • Triggers.js → Bundled daily/weekly/monthly job entry  │
│    points for time-driven triggers                      │
│                                                         │
│  Data Access Layer                                      │
│  • DataStore.js → sheet reads/writes, IDs, cache, hash   │
│                                                         │
│  Utilities Layer                                        │
│  • Utilities.js → email, dates, profile photos, mail    │
└────────────────────┬────────────────────────────────────┘
                     │ SpreadsheetApp / DriveApp / MailApp
┌────────────────────┴────────────────────────────────────┐
│        Google Sheets (Data Persistence Layer)           │
│  Tabs: Users | Projects | Tasks | Subtasks | Comments   │
│        Assignments | Agendas | Sharing | Sessions│
└─────────────────────────────────────────────────────────┘
```

### Frontend Architecture (Vue 3)

- **Reactive Data**: Refs for `users`, `projects`, `tasks`, `subtasks`, `assignments`, `comments`, `agendas`, `agendaShares`, and `agendaSessions`.
- **State Management**: Computed properties for current user, visibility, assignee summaries, project summaries, calendar entries, agenda ownership, shared agendas, supervisor selections, and supervisor completed assignments (`supervisorCompletedTasks`).
- **Data Sync**: `getGlobalVersionHash()` checks whether cached payload data is still current; if not, `getInitialPayload()` reloads app data.
- **Optimistic Updates**: Every write updates local state before calling the server. New records get temporary client IDs from `makeClientId()` (containing `-local-`, detected with `isClientId()`) and a `_syncing` flag that renders as **Syncing...**. When the server responds, temporary records are swapped for the real ones (`swapTempTask` for created or duplicated tasks); on failure the previous state is restored and `showToast()` explains what happened. Actions that need a real server ID (comments, duplicating, adding to To-Do, saving a new agenda's first session) stay disabled until it arrives. To-Do requests run one at a time through `enqueueTodoRequest()` so concurrent writes to the per-user list never overwrite each other. Opening an agenda is the one deliberate exception: it always fetches fresh data with `getAgendaDetails()` before showing the editor (see [Meeting Agendas](#meeting-agendas)).
- **UI Framework**: Tailwind CSS, Font Awesome icons, SortableJS/Vue Draggable, and Marked for assistant markdown rendering.

### Backend Communication

- **Web App Access**: Manifest uses `ANYONE` access and `USER_ACCESSING` execution.
- **Transport**: Client code calls server functions with `google.script.run`.
- **Response Shape**: Most mutation functions return JSON strings with `success` and optional `error`.
- **Locking**: `LockService` prevents race conditions during ID generation.

### Caching Strategy

| Level | Scope | TTL | Purpose |
|-------|-------|-----|---------|
| `REQUEST_CACHE` | Single Apps Script execution | Execution lifetime | Avoid repeated sheet reads in one request |
| `CacheService` | Script cache | 300 seconds | Cache `Users` table |
| `ScriptProperties` | Persistent | No TTL | ID counters, user settings, app data version |
| Browser storage | Current browser | Session/local storage | Logo processing and initial payload cache |

**Invalidation**: Every table write should call `invalidateTableCache(tableName)`, which clears request cache, removes the user cache when needed, and bumps `soar_data_version:last_updated`.

### Permission Model

- **Identity**: Current user is determined from the signed-in Google account email.
- **Manager Hierarchy**: Users have optional `Manager_ID`.
- **Task Assignment Permissions**: A user can assign tasks to themselves and users in their reporting tree. Supervisor selection UI lists direct reports.
- **Project Visibility**: Users see assigned projects and projects containing open tasks assigned to them, plus any Public Project they created or are shared on.
- **Creator Ownership**: Project creators are automatically assigned to their projects, and always retain visibility into every task in a Public Project regardless of claim status.
- **Task Claiming**: In a Public Project, any shared user (or the creator) may claim an unclaimed task, making themselves its sole assignee; only the claimer or the creator may unclaim it.

### Data Flow Example: Creating a Task

```
1. User clicks "+ Add Task" at the bottom of a project column.
2. Vue opens the "Add Task" modal for that project.
3. User fills Task Title, Due Date, Priority, Assigned To, Description, and optional Subtasks.
4. User clicks "Create Task". Vue closes the modal and immediately adds a temporary task, its assignments, and its subtasks (marked Syncing...).
5. Vue calls createTask(projectId, taskInput) with assignee User_IDs and subtask titles.
6. Apps Script validates project, title, assignees, assignee permissions, priority, and date.
7. Apps Script generates Task_ID (T-00000001 style) with LockService.
8. Apps Script appends a row to Tasks.
9. Apps Script appends one Assignments row per assignee.
10. Apps Script optionally appends Subtasks rows with S- IDs and Incomplete status.
11. Apps Script invalidates table caches and bumps the global data version.
12. Apps Script sends task-assignment notifications according to recipient settings.
13. Apps Script returns the created task, assignments, and subtasks.
14. Vue swaps the temporary records for the returned ones (or removes them and shows an error toast on failure).
```

---

## Data Model

### Entity Relationships

```
User (U-00000001)
├── manages → User[] via Users.Manager_ID
├── creates → Project[] via Projects.Creator_ID
├── creates → Agenda[] via Agendas.Creator_ID
├── completes → Task[] via Tasks.Completed_By
└── comments on → Task comments via Comments.Commenter_ID

Project (P-00000001)
├── contains → Task[] via Tasks.Project_ID
├── assigned to → User[] via Assignments.Assignment_ID = Project_ID
├── has visual color via Projects.Color_Scheme
└── when Is_Public, shared with → User[] via Project_Shares

Task (T-00000001)
├── belongs to → Project via Tasks.Project_ID
├── assigned to → User[] via Assignments.Assignment_ID = Task_ID (zero assignees = unclaimed, only possible in a public project)
├── contains → Subtask[] via Subtasks.Task_ID
├── receives → Comment[] via Comments.Topic_ID
└── completed by → User via Tasks.Completed_By

Subtask (S-00000001)
├── belongs to → Task via Subtasks.Task_ID
└── has Status = Incomplete or Complete

Comment (C-00000001)
├── on → Task via Comments.Topic_ID
├── by → User via Comments.Commenter_ID
└── mentions → User[] extracted from content handles

Agenda (A-00000001)
├── created by → User via Agendas.Creator_ID
├── contains → AgendaSession[] via Sessions.Agenda_ID
└── shared with → User[] via Sharing

AgendaSession (AS-00000001)
├── belongs to → Agenda via Sessions.Agenda_ID
└── stores session content as Content_JSON

Assignment
├── Assignment_ID = Task_ID or Project_ID
└── Assignee_ID = User_ID

Project_Shares
├── Project_ID = Project_ID
└── User_ID = User_ID with access to a public project
```

### ID Generation Pattern

Primary keys are human-readable, auto-incrementing, and zero-padded:

- **Users**: `U-00000001`, `U-00000002`, ...
- **Projects**: `P-00000001`, `P-00000002`, ...
- **Tasks**: `T-00000001`, `T-00000002`, ...
- **Subtasks**: `S-00000001`, `S-00000002`, ...
- **Comments**: `C-00000001`, `C-00000002`, ...
- **Agendas**: `A-00000001`, `A-00000002`, ...
- **Agenda Sessions**: `AS-00000001`, `AS-00000002`, ...

Generated by Apps Script with synchronized locking to prevent race conditions.

### Data Dictionary

> **Notes**
> - **Can Be Null = No** means the field is required at creation time unless auto-filled by the system.
> - Foreign-key relationships are enforced by application logic, not by Google Sheets.
> - Dates are stored as Sheets date/datetime values and serialized for the client.

#### Users

| Field | Type | Description | Can Be Null |
|---|---|---|---|
| `User_ID` | String, auto-increment | Format: `U-00000000` | No |
| `Email` | Email address | Unique login identifier | No |
| `Name` | String | Display name | No |
| `Manager_ID` | String, User_ID reference | Manager's `User_ID` | Yes |
| `Profile_Pic_Url` | URL | Google Account profile photo | Yes |

#### Projects

| Field | Type | Description | Can Be Null |
|---|---|---|---|
| `Project_ID` | String, auto-increment | Format: `P-00000000` | No |
| `Project_Title` | String | Display title | No |
| `Description` | String | Goals and scope | Yes |
| `Status` | String | `Not Started`, `In Progress`, `Completed`, `Delayed` (`Completed` is set only by `setProjectCompletion`) | No |
| `Created_Date` | DateTime | Auto-populated at creation | No |
| `Due_Date` | Date | Planned completion date | Yes |
| `Creator_ID` | String, User_ID reference | Project creator | No |
| `Color_Scheme` | String | One of 10 keys: `suu_red` (default), `sunset_orange`, `amber_gold`, `emerald_green`, `ocean_teal`, `sky_blue`, `deep_indigo`, `soft_violet`, `rose_pink`, `pearl_white` | Yes |
| `Is_Public` | Boolean | Whether the project is a Public Project (see [Public Projects and Task Claiming](#public-projects-and-task-claiming)) | No |

#### Tasks

| Field | Type | Description | Can Be Null |
|---|---|---|---|
| `Task_ID` | String, auto-increment | Format: `T-00000000` | No |
| `Project_ID` | String, Project_ID reference | Parent project | No |
| `Task_Title` | String | Display title | No |
| `Description` | String | Task details | Yes |
| `Status` | String | `Not Started`, `Upcoming`, `Review`, `In Progress`, `Ongoing`, `On Hold`, `Cancelled`, `Complete` | No |
| `Priority` | String | `High`, `Medium`, `Low`, or blank | Yes |
| `Created_Date` | DateTime | Auto-populated at creation | No |
| `Due_Date` | Date | Planned completion date | Yes |
| `Creator_ID` | String, User_ID reference | User who created the task | No |
| `Completed_By` | String, User_ID reference | User who completed the task | Yes |
| `Completed_At` | DateTime | Completion timestamp | Yes |
| `Recurrence_Rule` | String | `Daily`, `Weekly`, `Monthly`, `Yearly`, or blank for a one-off task | Yes |
| `Recurrence_Interval` | Number | Repeat every N days/weeks/months/years; blank when `Recurrence_Rule` is blank | Yes |
| `Recurrence_End_Date` | Date | Optional date after which the series stops generating new occurrences | Yes |

#### Subtasks

| Field | Type | Description | Can Be Null |
|---|---|---|---|
| `Subtask_ID` | String, auto-increment | Format: `S-00000000` | No |
| `Task_ID` | String, Task_ID reference | Parent task | No |
| `Subtask_Title` | String | Display title | No |
| `Status` | String | `Incomplete` or `Complete` | No |

#### Comments

| Field | Type | Description | Can Be Null |
|---|---|---|---|
| `Comment_ID` | String, auto-increment | Format: `C-00000000` | No |
| `Topic_ID` | String | Active UI uses `Task_ID` | No |
| `Topic_Type` | String | Active UI writes `Task` | No |
| `Commenter_ID` | String, User_ID reference | Comment author | No |
| `Content` | String | Comment text with optional `@handle` mentions | No |
| `Timestamp` | DateTime | Auto-populated at creation | No |
| `Is_Resolved` | Boolean | Whether comment is hidden from active list | No |

#### Assignments

| Field | Type | Description | Can Be Null |
|---|---|---|---|
| `Assignment_ID` | String | Task_ID or Project_ID | No |
| `Assignee_ID` | String | User_ID of assigned user | No |

#### Project_Shares

| Field | Type | Description | Can Be Null |
|---|---|---|---|
| `Project_ID` | String, Project_ID reference | Shared public project | No |
| `User_ID` | String, User_ID reference | User with access | No |

#### Agendas

| Field | Type | Description | Can Be Null |
|---|---|---|---|
| `Agenda_ID` | String, auto-increment | Format: `A-00000000` | No |
| `Title` | String | Agenda title | No |
| `Creator_ID` | String, User_ID reference | Agenda creator | No |
| `Created_Date` | DateTime | Auto-populated at creation | No |
| `Description` | String | Optional description shown on the agenda card and editable in the editor | Yes |
| `Content_JSON` | JSON string | Legacy field — retained for migration purposes; session content is now stored in `Sessions` | Yes |
| `Agenda_Date` | Date | Legacy field — retained for migration purposes; session dates are now stored in `Sessions` | Yes |

#### Sessions

| Field | Type | Description | Can Be Null |
|---|---|---|---|
| `Session_ID` | String, auto-increment | Format: `AS-00000000` | No |
| `Agenda_ID` | String, Agenda_ID reference | Parent agenda | No |
| `Session_Date` | Date | Date of this meeting session | Yes |
| `Content_JSON` | JSON string | Array of headers containing text items and linked task items | Yes |
| `Created_Date` | DateTime | Auto-populated at creation | No |

#### Sharing

| Field | Type | Description | Can Be Null |
|---|---|---|---|
| `Agenda_ID` | String, Agenda_ID reference | Shared agenda | No |
| `User_ID` | String, User_ID reference | User with access | No |

#### Issues

| Field | Type | Description | Can Be Null |
|---|---|---|---|
| `Issue_ID` | String, auto-increment | Format: `I-00000000` | No |
| `Timestamp` | DateTime | When the ticket was logged | No |
| `User_Email` | Email address | Reporter's Google account email | No |
| `Issue_Description` | String | Full bug description generated by the AI assistant | No |
| `Status` | String | `New`, `Complete` | No |
| `GitHub_Issue_Number` | Number | Corresponding GitHub issue number, if created | Yes |

---

## Configuration

### appsscript.json

The manifest file defines permissions, runtime, and deployment settings:

```json
{
  "timeZone": "America/Denver",
  "dependencies": {},
  "oauthScopes": [
    "https://www.googleapis.com/auth/script.external_request",
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/userinfo.email",
    "https://www.googleapis.com/auth/userinfo.profile",
    "https://www.googleapis.com/auth/script.send_mail",
    "https://www.googleapis.com/auth/drive.metadata.readonly"
  ],
  "webapp": {
    "access": "ANYONE",
    "executeAs": "USER_ACCESSING"
  },
  "exceptionLogging": "STACKDRIVER",
  "runtimeVersion": "V8"
}
```

**Key settings**:

- **timeZone**: Used for due date handling and digest/reminder scheduling.
- **script.external_request**: Needed by the optional Gemini assistant.
- **spreadsheets**: Needed for all Google Sheets storage.
- **userinfo.email/profile**: Needed to identify users and fetch profile info.
- **script.send_mail**: Needed for notification emails.
- **drive.metadata.readonly**: Used to read spreadsheet last-updated metadata for version hashing.
- **webapp.access**: `ANYONE` allows the deployed URL to load; users still identify through Google account email.
- **webapp.executeAs**: `USER_ACCESSING` runs as the accessing user.
- **runtimeVersion**: `V8` required.

### Script Properties

| Property | Required | Purpose |
|---|---:|---|
| `GEMINI_API_KEY` | Optional | Enables SOAR Assistant calls to Gemini. |
| `GITHUB_PAT` | Optional | GitHub Personal Access Token for the support ticketing integration. Must have write access to issues on `nathanwiggins/soar`. Can be set manually or by running `setGithubPat` in `Token.js`. |
| `soar_data_version:last_updated` | Auto-created | App data version for cache invalidation. |
| `soar_next_id:{Sheet}:{Prefix}` | Auto-created | ID counters for generated IDs. |
| `soar_user_settings:{email}` | Auto-created | User font size and notification settings. |
| `soar_sort:{email}:projects` | Auto-created | Per-user ordered array of Project_IDs for project column order. |
| `soar_sort:{email}:tasks` | Auto-created | Per-user ordered array of Task_IDs for task card order. |
| `soar_todo:{email}` | Auto-created | Per-user To-Do list stored as a JSON array of items. |
| `soar_todo_counter` | Auto-created | Monotonically incrementing counter for To-Do item ID generation. |

### Time-Driven Triggers

Some background jobs are only useful when run on a schedule, and `clasp push` cannot install triggers. Rather than installing one trigger per job, each cadence is bundled into a single entry-point function in `Triggers.js`. After deploying, open the Apps Script editor's **Triggers** page (clock icon) and add one time-driven trigger for each of these functions:

- `runDailyTriggers` — daily. Runs, in order: `processRecurringTasks` (advances recurring tasks whose due date has arrived), `syncDailyGitHubStatus` (syncs pending support tickets with GitHub Issues; requires `GITHUB_PAT`), `sendDueDateReminderNotifications` (sends **Due-date reminders**; dedupes by day, so running it more than once daily has no effect), and `purgeCompletedTasksPastDue` (deletes completed tasks and their assignments 30 days after completion, skipping tasks in completed projects). Each job is wrapped individually, so one job failing does not stop the others from running.
- `runWeeklyTriggers` — weekly. Runs `sendWeeklyDigestNotifications`, which sends the **Weekly digest** notification summarizing each user's open tasks.
- `runMonthlyTriggers` — monthly. Reserved for future monthly jobs; currently a no-op.

Configuration: choose the function, **Time-driven** → **Day timer** (or **Week timer** / **Month timer** as appropriate), and pick any hourly window.

### Spreadsheet Setup

Each sheet tab requires specific column headers. Keep these names exact.

**Users**:
```
User_ID | Email | Name | Manager_ID | Profile_Pic_Url
```

**Projects**:
```
Project_ID | Project_Title | Description | Status | Created_Date | Due_Date | Creator_ID | Color_Scheme | Is_Public
```

Note: `Is_Public` (and `Color_Scheme`) are added automatically to the sheet on first use if missing, so existing spreadsheets do not need manual migration.

**Tasks**:
```
Task_ID | Project_ID | Task_Title | Description | Status | Priority | Created_Date | Due_Date | Creator_ID | Completed_By | Completed_At | Recurrence_Rule | Recurrence_Interval | Recurrence_End_Date
```

**Subtasks**:
```
Subtask_ID | Task_ID | Subtask_Title | Status
```

**Comments**:
```
Comment_ID | Topic_ID | Topic_Type | Commenter_ID | Content | Timestamp | Is_Resolved
```

**Assignments**:
```
Assignment_ID | Assignee_ID
```

**Agendas**:
```
Agenda_ID | Title | Creator_ID | Created_Date | Content_JSON | Description | Agenda_Date
```

**Sessions**:
```
Session_ID | Agenda_ID | Session_Date | Content_JSON | Created_Date
```

**Sharing**:
```
Agenda_ID | User_ID
```

**Project_Shares**:
```
Project_ID | User_ID
```

Note: created automatically the first time a project is made public, so it does not need to be added manually in advance.

**Issues**:
```
Issue_ID | Timestamp | User_Email | Issue_Description | Status | GitHub_Issue_Number
```

---

## API Reference

Most server functions return a JSON string. The client parses the response with `parseRunResponse()`.

### User Functions

#### `addUser(userInput)`
Creates a user record. The onboarding **Create Account** modal calls this function with the signed-in email.

**Parameters**:
- `userInput.email` (string): required user email.
- `userInput.name` (string): required display name.
- `userInput.managerId` (string, optional): selected manager `User_ID`.

**Returns**: `{success: true, user: {...}, created: true}` for a new user, `{success: true, user: {...}, created: false}` for an existing user, or `{success: false, error: "..."}`

#### `updateCurrentUserProfile(profileInput)`
Updates the logged-in user's profile.

**Parameters**:
- `profileInput.name` (string): display name.
- `profileInput.email` (string): email value from profile form.

**Returns**: `{success: true, user: {...}}`

### Project Functions

#### `createProject(projectInput)`
Creates a new project and assigns it to the creator.

**Parameters**:
- `projectInput.projectTitle` (string): required project title.
- `projectInput.description` (string, optional): project description.
- `projectInput.status` (string): `Not Started`, `In Progress`, or `Delayed`. `Completed` is saved as `Not Started`; use `setProjectCompletion()` to complete a project.
- `projectInput.dueDate` (string, optional): `YYYY-MM-DD`.
- `projectInput.colorScheme` (string, optional): one of the 10 color scheme keys — `suu_red`, `sunset_orange`, `amber_gold`, `emerald_green`, `ocean_teal`, `sky_blue`, `deep_indigo`, `soft_violet`, `rose_pink`, `pearl_white`; defaults to `suu_red`.
- `projectInput.isPublic` (boolean, optional): marks the project as a Public Project.
- `projectInput.sharedUserIds` (array, optional): `User_ID` values to share the project with; only applied when `isPublic` is true.

**Returns**: `{success: true, project: {...}, assignment: {...}, shares: [...]}`

#### `updateProject(projectId, projectInput)`
Updates project metadata.

**Parameters**:
- `projectId` (string): Project_ID to update.
- `projectInput.projectTitle`, `description`, `status`, `dueDate`, `colorScheme`, `isPublic`, `sharedUserIds`.

**Net Effect**: Replaces the project's `Project_Shares` rows with `sharedUserIds` when `isPublic` is true, or clears them when false. `status` can't complete or reopen a project: a completed project keeps its `Completed` status, and a request to set `Completed` on an open project keeps its current status. Use `setProjectCompletion()` for both. Returns `{success: false, error: '...'}` without writing anything if `isPublic` is being turned off while the project still has unclaimed tasks (see `getUnclaimedTaskIdsForProject`).

**Returns**: `{success: true, project: {...}, shares: [...]}`

#### `deleteProject(projectId)`
Deletes the project row, tasks in that project, assignment rows for those deleted tasks, and any `Project_Shares` rows for the project. It does not currently remove the project creator assignment row from `Assignments`. Only the project creator may call this; others receive an error.

**Returns**: `{success: true, projectId: "P-00000001"}`

#### `setProjectCompletion(projectId, completed)`
Sets the project's `Status` to `Completed` (when `completed` is `true`) or `In Progress` (when `false`). Only the project creator may call this; others receive an error.

**Returns**: `{success: true, project: {...}}`

#### `reorderProjects(orderedProjectIds)`
Persists project display order by rewriting project rows in the supplied order. Deprecated in favor of per-user ordering via `saveUserSortOrder()`.

### Task Functions

#### `createTask(projectId, taskInput)`
Creates a new task inside a project.

**Parameters**:
- `projectId` (string): parent Project_ID.
- `taskInput.taskTitle` (string): required task title.
- `taskInput.description` (string, optional): task description.
- `taskInput.priority` (string, optional): `High`, `Medium`, or `Low`.
- `taskInput.dueDate` (string, optional): `YYYY-MM-DD`.
- `taskInput.recurrenceRule` (string, optional): `Daily`, `Weekly`, `Monthly`, or `Yearly`. Requires `dueDate` to be set.
- `taskInput.recurrenceInterval` (number, optional): repeat every N days/weeks/months/years; defaults to `1`.
- `taskInput.recurrenceEndDate` (string, optional): `YYYY-MM-DD` after which the series stops generating new occurrences.
- `taskInput.assigneeIds` (array): required list of `User_ID` values for a task in a private project. Ignored for a task in a Public Project — those tasks are always created unclaimed (zero assignees).
- `taskInput.subtasks` (array, optional): list of subtask title strings.

**Returns**: `{success: true, task: {...}, assignments: [...], subtasks: [...]}`

#### `duplicateTask(taskId, targetProjectId)`
Creates an independent copy of a task, including its assignees and subtasks, in the same project or in another project. The current user does not need to be the creator of either project.

**Parameters**:
- `taskId` (string): Task_ID to duplicate.
- `targetProjectId` (string, optional): Project_ID to place the copy in. Defaults to the source task's project. Must be an existing project.

**Net Effect**: Copies `Task_Title`, `Description`, `Priority`, assignees, and subtask titles into a new task with a new `Task_ID` in the target project. `Due_Date` is copied only when the target is the source task's own project; a copy placed in a different project starts with no due date. If the target is a Public Project, the copy is created unclaimed (zero assignees). If the target is a different private project, source assignees outside the current user's assignable set (themselves and their reporting chain, per `getAssignableUserIdsForUser`) are dropped. If the target is a private project and no assignees remain, the current user becomes the copy's sole assignee. Resets `Status` to `Not Started` and subtasks to `Incomplete`, clears completion fields, and sets `Creator_ID` to the current user. Comments are not copied. Sends task-assignment notifications to the copied assignees, same as `createTask`.

**Returns**: `{success: true, task: {...}, assignments: [...], subtasks: [...]}`

The client shows the copy immediately using the same assignee and subtask rules, then replaces it with the returned records.

#### `updateTask(taskId, taskInput)`
Updates task metadata, project, assignees, and newly added subtasks.

**Parameters**:
- `taskId` (string): Task_ID to update.
- `taskInput.taskTitle`, `description`, `status`, `priority`, `dueDate`, `projectId`, `assigneeIds`, `newSubtasks`.
- `taskInput.recurrenceRule`, `recurrenceInterval`, `recurrenceEndDate` — same rules as `createTask()`; setting `recurrenceRule` to blank turns recurrence off.
- `assigneeIds` is ignored for a task in a Public Project — assignment changes for those tasks only happen through `claimTask()`/`unclaimTask()`.

**Returns**: `{success: true, task: {...}, assignments: [...], newSubtasks: [...]}`

#### `claimTask(taskId)`
Lets the current user claim an unclaimed task in a Public Project, becoming its sole assignee. Requires the project to be public, the current user to be shared on it (or be its creator), and the task to currently have zero assignees.

**Returns**: `{success: true, taskId: "T-00000001", assignment: {...}}`

#### `unclaimTask(taskId)`
Removes the assignee from a claimed task in a Public Project, returning it to the shared pool. Only the current sole assignee or the project creator may call this.

**Returns**: `{success: true, taskId: "T-00000001"}`

#### `updateTaskStatus(taskId, newStatus)`
Updates only a task's status. Completion fields are populated when the new status is `Complete`.

#### `completeTask(taskId)`
Marks a task as completed and records completion timestamp and completing user.

**Net Effect**: Sets `Status = "Complete"`, `Completed_By = current_user`, `Completed_At = now()`.

#### `deleteTask(taskId)`
Deletes a task and related assignment rows. Only the task creator may call this; others receive an error.

#### `deleteTask(taskId)` from **Completed Tasks**
The **Delete Permanently** button in **Completed Tasks** calls the same backend `deleteTask(taskId)` function after a stronger confirmation message. The creator-only restriction applies here as well.

#### `moveTaskToProject(taskId, newProjectId)`
Moves a task to another project by updating its `Project_ID`. Enforces that the calling user is the creator of both the source and target project. Returns an error if the permission check fails. Moving an unclaimed task (zero assignees) out of a Public Project automatically assigns the moving creator to it, so it never lands in the destination project with no assignee.

**Returns**: `{success: true, assignment: {Assignment_ID, Assignee_ID} | null}`, where `assignment` is the auto-created assignment when one was added.

#### `processRecurringTasks()`
Background job intended to run via the daily `runDailyTriggers()` entry point — see [Time-Driven Triggers](#time-driven-triggers). Scans `Tasks` for rows with a non-blank `Recurrence_Rule` whose `Due_Date` has arrived (is today or earlier), creates the next occurrence with the due date advanced by `Recurrence_Interval` (skipping ahead past any already-elapsed occurrences), and copies its assignees and subtasks (reset to `Incomplete`). The original row's `Recurrence_Rule`/`Recurrence_Interval`/`Recurrence_End_Date` are cleared so it does not spawn duplicates on the next run; the new occurrence carries the recurrence forward. If `Recurrence_End_Date` is set and the next occurrence would fall after it, the series ends instead of creating a new task. Sends the same **Task assignments** notification a manually-created task would send. Requires the `Recurrence_Rule`, `Recurrence_Interval`, and `Recurrence_End_Date` columns to exist on `Tasks`; returns `0` and does nothing otherwise. Returns the number of occurrences created.

#### `saveUserSortOrder(entityType, orderedIds)`
Persists a user's personal display order for `'projects'` or `'tasks'` to `PropertiesService`. Only affects the calling user's view — other users' orders are unchanged.

#### `updateTaskProjectAndOrder(taskId, newProjectId, orderedTaskIdsInProject)`
Legacy function that moves a task to another project and reorders the destination project's sheet rows. Superseded by `moveTaskToProject()` + `saveUserSortOrder()`.

#### `purgeCompletedTasksPastDue()`
Deletes completed tasks, plus their assignment rows, once they have been complete for 30 days (`COMPLETED_TASK_RETENTION_DAYS`), based on `Completed_At`. Completed tasks with no valid `Completed_At` fall back to the old rule and are deleted once their due date has passed. Tasks whose project has status `Completed` are never deleted. Has no internal caller; intended to run via the daily `runDailyTriggers()` entry point — see [Time-Driven Triggers](#time-driven-triggers).

### Subtask Functions

#### `addSubtask(taskId, subtaskTitle)`
Adds an `Incomplete` subtask to an existing task.

#### `updateSubtaskStatus(subtaskId, isComplete)`
Sets a subtask status to `Complete` or `Incomplete`.

#### `updateSubtaskTitle(subtaskId, title)`
Updates an existing subtask title.

#### `deleteSubtask(subtaskId)`
Deletes a subtask from a task.

#### `reorderSubtasks(taskId, orderedSubtaskIds)`
Persists subtask display order for a task.

### Comment Functions

#### `getCommentsByTopic(topicId)`
Returns unresolved comments for a task topic.

#### `addComment(topicId, commentInput)`
Creates a task comment and sends mention notifications.

**Parameters**:
- `topicId` (string): active UI uses Task_ID.
- `commentInput.content` (string): comment text with optional `@handle` mentions.

**Returns**: `{success: true, comment: {...}}`

#### `deleteComment(commentId)`
Deletes a comment.

#### `resolveComment(commentId)`
Marks a comment as resolved.

### Agenda Functions

#### `createAgenda(title)`
Creates a new blank agenda template (no sessions).

**Returns**: `{success: true, agenda: {...}}`

#### `getAgendaDetails(agendaId)`
Returns the current server copy of one agenda, its sessions (sorted by date descending), and its sharing rows. Called every time the agenda editor opens. Fails with `removed: true` if the agenda no longer exists or the current user is neither its creator nor shared on it.

**Returns**: `{success: true, agenda: {...}, sessions: [...], shares: [{Agenda_ID, User_ID}]}`

#### `updateAgenda(agendaId, title, description, sharedUserIds, baseAgenda)`
Updates an agenda's title, description, and sharing permissions. Runs under a script lock.

**Parameters**:
- `agendaId` (string): Agenda_ID.
- `title` (string): agenda title.
- `description` (string): agenda description.
- `sharedUserIds` (array): `User_ID` values with access.
- `baseAgenda` (object, optional): `{title, description, sharedUserIds}` as they were when the editor opened. When provided, the save is merged with whatever is currently stored. A field changed only by someone else keeps their value, a field you changed takes yours (yours wins if both changed it), and the share list becomes the stored list plus the users you added minus the users you removed. Without it, the values overwrite the stored ones.

**Returns**: `{success: true, agenda: {...}, shares: [...], merged: boolean, conflicts: [string]}`, where `merged` is `true` when both you and someone else changed the agenda, and `conflicts` describes fields you both changed.

#### `deleteAgenda(agendaId)`
Deletes an agenda, all its sessions, and associated sharing permissions. Only the agenda creator may call this; others receive an error.

#### `createAgendaSession(agendaId, sessionDate, contentJson)`
Creates a new session for the agenda. Only the agenda creator may call this.

**Parameters**:
- `agendaId` (string): Agenda_ID.
- `sessionDate` (string): `YYYY-MM-DD` meeting date.
- `contentJson` (string): stringified JSON array of agenda sections/items.

**Returns**: `{success: true, session: {...}}`

#### `updateAgendaSession(sessionId, sessionDate, contentJson, baseSession)`
Updates an existing session's date and content. Runs under a script lock so two saves never interleave.

**Parameters**:
- `sessionId` (string): Session_ID.
- `sessionDate` (string): `YYYY-MM-DD` meeting date.
- `contentJson` (string): stringified JSON array of agenda sections/items.
- `baseSession` (object, optional): `{sessionDate, contentJson}` as they were when the editor loaded this session. When provided and the stored content has changed since, `mergeAgendaContent()` performs a three-way merge of base, your content, and the stored content, matching headers and items by `id`:
  - Additions from either side are kept. One-sided edits, deletions, moves, and reorders are applied.
  - When both sides edited the same text item, both versions are kept (the other person's version is inserted right after yours with a new `id`).
  - When both changed the same header title, the item's header, or the session date, your value wins.
  - An edit beats a deletion. Items whose header no longer exists move to a new **Recovered items** header.
  - If only the stored copy changed, it is kept as-is. Without `baseSession`, the content overwrites the stored copy.

**Returns**: `{success: true, session: {...}, merged: boolean, conflicts: [string]}`, where `merged` is `true` when both you and someone else changed the session, and `conflicts` holds human-readable descriptions of overlapping edits.

#### `getAgendaSessions(agendaId)`
Returns all sessions for an agenda sorted by date descending.

**Returns**: `{success: true, sessions: [...]}`

#### `deleteAgendaSession(sessionId)`
Deletes a single agenda session. Only the creator of the parent agenda may call this; others receive an error.

**Returns**: `{success: true, sessionId: "..."}`

### Settings Functions

#### `persistCurrentUserSettings(settingsInput)`
Persists current user's font scale and notification settings, the board and calendar hidden-project lists (`hiddenProjectIds`, `calendarHiddenProjectIds`), and whether completed tasks are shown on the board (`showCompletedTasks`, default `true`). Keys left out of `settingsInput` keep their saved values.

#### `getUserSettingsByEmail(email)`
Loads stored settings or defaults.

### To-Do Functions

Each user's To-Do list is a JSON array stored in the `soar_todo:{email}` Script Property. Items have `id`, `type` (`text`, `project`, `task`, or `subtask`), `label`, `linkedId`, and `completed`.

#### `getTodoList()`
Returns the current user's items.

**Returns**: `{success: true, items: [...]}`

#### `appendTodoTextItem(itemId, label)`
Appends a plain-text item. Uses the client-supplied `itemId` when given (generating one with the `soar_todo_counter` property otherwise), and does nothing if an item with that ID already exists.

**Returns**: `{success: true, items: [...]}`

#### `addLinkedTodoItem(type, linkedId, label, itemId)`
Appends an item linked to a project, task, or subtask. Uses the client-supplied `itemId` when it is not already taken. If the entity is already on the list, nothing is added.

**Returns**: `{success: true, items: [...], alreadyLinked?: true}`

#### `toggleTodoItemComplete(itemId, completed)`
Sets an item's `completed` flag. For a linked item whose entity still exists, also updates the entity's status (`Complete`/`Not Started` for tasks via `updateTaskStatus`, `setProjectCompletion` for projects, which only the project creator may do, `Complete`/`Incomplete` for subtasks). If that status update fails, the To-Do item is left unchanged and the error is returned.

**Returns**: `{success: true, items: [...], task: {...} | null}`, where `task` is the updated task row for linked task items.

#### `removeTodoItem(itemId)`
Removes one item.

#### `resetTodoList()`
Removes every item without changing linked entities.

#### `saveTodoList(itemsJson)`
Overwrites the whole list. The client uses it to persist drag-and-drop reordering.

### Notification Functions

These functions are normally called internally:

- `sendTaskAssignmentNotifications(task, assigneeIds, assignedByUserId)`
- `sendMentionNotifications(comment, topicId, commenter, mentionedUsers)`
- `sendTaskCompletedNotifications(task, assigneeIds, completedByUserId)`
- `sendManagerAccountCreatedNotification(createdUser)`
- `sendAgendaShareNotifications(agenda, sharedUserIds, sharedByUserId)`

These functions have no internal caller and are intended to run via the bundled trigger entry points in `Triggers.js` — see [Time-Driven Triggers](#time-driven-triggers):

- `sendDueDateReminderNotifications()` — called by `runDailyTriggers()`.
- `sendWeeklyDigestNotifications()` — called by `runWeeklyTriggers()`.

### Bootstrap, Versioning, and Chat

#### `getInitialPayload()`
Fetches initial app state.

**Returns**:
```json
{
  "currentUserEmail": "user@example.com",
  "currentUserExists": true,
  "requiresAccountSetup": false,
  "users": [],
  "projects": [],
  "tasks": [],
  "subtasks": [],
  "assignments": [],
  "agendas": [],
  "agendaShares": [],
  "projectShares": [],
  "agendaSessions": [],
  "comments": [],
  "currentUserSettings": {},
  "versionHash": "...",
  "lastUpdated": "..."
}
```

#### `getGlobalVersionHash()`
Returns a version hash based on spreadsheet metadata and app data version.

#### `askGeminiAssistant(conversationHistory, userContext)`
Calls Gemini with SOAR assistant instructions, `Tutorial.html`, recent conversation history, and current UI context. Requires Script Property `GEMINI_API_KEY`. Returns `{success, text, ticketLogged}` — `ticketLogged` is `true` when the response triggered automatic ticket creation.

#### `logSupportTicket(issueSummary)`
Logs a support ticket and immediately creates a GitHub issue. If `GITHUB_PAT` is configured, POSTs to the GitHub API and sets `Status` to `"Pending"` with the new issue number. If the PAT is missing or the API call fails, the row is stored with `Status` `"New"` as a fallback. Called automatically by `askGeminiAssistant()` when the AI response contains a confirmed ticket marker.

**Returns**: `{success: true, issueId: "ISSUE-00000001"}` or `{success: false, error: "..."}`

#### `syncDailyGitHubStatus()`
Background job intended to run via the daily `runDailyTriggers()` entry point — see [Time-Driven Triggers](#time-driven-triggers). Reads all `"Pending"` issues from the `Issues` sheet, fetches each corresponding GitHub issue, and marks closed ones as `"Complete"` while emailing the reporting user. Requires Script Property `GITHUB_PAT`.

### Trigger Entry Points

#### `runDailyTriggers()`
Calls `processRecurringTasks()`, `syncDailyGitHubStatus()`, `sendDueDateReminderNotifications()`, and `purgeCompletedTasksPastDue()` in order, each wrapped in its own `try`/`catch` so one job throwing doesn't stop the rest from running. Intended to be the single function an admin schedules on a daily time-driven trigger — see [Time-Driven Triggers](#time-driven-triggers).

#### `runWeeklyTriggers()`
Calls `sendWeeklyDigestNotifications()`. Intended to be scheduled on a weekly time-driven trigger.

#### `runMonthlyTriggers()`
Currently a no-op; reserved as the scheduling entry point for future monthly background jobs.

---

## Development

### Adding a New Feature

#### 1. Extend the Data Model

If your feature requires new data:
1. Create a new sheet tab for the entity.
2. Define column headers and update [Spreadsheet Setup](#spreadsheet-setup).
3. Add CRUD functions to a new service file, or extend the relevant existing service file.

#### 2. Add Backend Logic

Use the existing service pattern:

```javascript
function createNewThing(input) {
  try {
    const title = input && input.title ? input.title.toString().trim() : '';
    if (!title) throw new Error('Title is required.');

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('NewThings');
    if (!sheet) throw new Error('NewThings sheet was not found.');

    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const headerIndex = getHeaderIndex(headers);
    const row = new Array(headers.length).fill('');

    if (headerIndex.NewThing_ID !== undefined) row[headerIndex.NewThing_ID] = generateNextId('NewThings', 'N');
    if (headerIndex.Title !== undefined) row[headerIndex.Title] = title;
    if (headerIndex.Created_Date !== undefined) row[headerIndex.Created_Date] = new Date();

    appendRows(sheet, [row]);
    invalidateTableCache('NewThings');

    return JSON.stringify({ success: true });
  } catch (error) {
    return JSON.stringify({ success: false, error: error.message || 'Failed to create item.' });
  }
}
```

#### 3. Extend Frontend UI

In [App.js.html](App.js.html), add Vue state and methods as needed:

- new `ref()` data collections;
- computed properties for derived state;
- `google.script.run` calls;
- new view sections or modals in [Index.html](Index.html);
- navigation updates if the feature needs a new tab.

#### 4. Add Email Notifications (if applicable)

In [Notifications.js](Notifications.js), add notification helpers and check user preferences with `isNotificationEnabledForUser()` or `isNotificationEnabledForEmail()`.

#### 5. Test & Document

- Test with an Apps Script test deployment.
- Verify frontend calls and sheet writes.
- Check browser console and Apps Script **Executions** logs.
- Update this README and, if assistant behavior changes, [Tutorial.html](Tutorial.html).

### Code Organization

- **Utilities.js**: Shared helpers for identity, profile photos, email validation, date parsing, mail sending, and client serialization.
- **DataStore.js**: Data access layer, cache invalidation, version hashing, ID generation, row writes/deletes.
- **Users.js**: User creation, onboarding, profile updates, and user lookup.
- **Projects.js**: Project CRUD, color schemes, creator assignment, project ordering.
- **Tasks.js**: Task CRUD, status flow, assignment validation, task moving/order, completed-task purge.
- **Subtasks.js**: Subtask CRUD and ordering.
- **Comments.js**: Task comments, resolved state, mention extraction.
- **Agendas.js**: Agenda CRUD and sharing rows.
- **TodoList.js**: Per-user To-Do list storage and linked-item completion.
- **Notifications.js**: Email notification workflows.
- **Settings.js**: Per-user notification and font-scale settings.
- **Bootstrap.js**: Initial app payload.
- **Chat.js**: Optional Gemini assistant bridge.
- **Code.js**: Web app entry point (`doGet()`) and HTML include helper.
- **Index.html**: HTML template and UI markup.
- **App.js.html**: Vue app logic.
- **Tutorial.html**: Assistant tutorial content loaded by `Chat.js`.

### Running Tests

Currently, Apps Script testing is manual:

1. Deploy as test deployment: **Deploy** → **Test deployments**.
2. Open the URL in a browser.
3. Verify features end-to-end.
4. Check browser console for errors.
5. Review Apps Script logs in the **Executions** tab.

For repository-level validation, run a syntax-oriented check such as:

```bash
node --check /tmp/combined-soar-js.js
```

where `/tmp/combined-soar-js.js` is a temporary file built from the `.js` files after stripping Apps Script HTML wrappers if needed.

### Code Style & Conventions

- **Functions**: camelCase (for example, `createTask()`, `getInitialPayload()`).
- **Variables**: camelCase for locals; UPPER_CASE for constants.
- **Responses**: Return JSON strings with `{success: false, error: "message"}` on failures.
- **Validation**: Validate all inputs at function entry points.
- **Caching**: Call `invalidateTableCache(tableName)` after writes.
- **Imports**: Do not wrap imports in try/catch blocks.

---

## Troubleshooting

### App won't load / blank screen

**Causes & Solutions**:
1. **Deployment URL is wrong**: Verify you deployed as **Web app** and are using the current deployment URL.
2. **Apps Script hasn't mounted Vue**: Check browser console for JavaScript errors.
3. **Sheet tabs missing**: Verify all 8 tabs exist: `Users`, `Projects`, `Tasks`, `Subtasks`, `Comments`, `Assignments`, `Agendas`, `Sharing`.
4. **Sheet headers are wrong**: Verify exact headers in [Spreadsheet Setup](#spreadsheet-setup).
5. **Apps Script permissions not granted**: Refresh page and authorize requested scopes.

**Debug steps**:
- Open browser DevTools (F12).
- Check **Console** for JavaScript errors.
- Check **Network** for failed calls.
- Open Apps Script editor and check **Executions** logs.

### Create Account modal keeps appearing

**Possible Causes**:
1. The signed-in email is not in `Users.Email`.
2. Email has extra spaces or different casing in the sheet.
3. The web app is executing under a context that cannot read the current user's email.

**Solutions**:
- Confirm `Users` has an exact email for the signed-in account.
- Use the **Create Account** modal and click **Create Account**.
- Confirm manifest scopes include `userinfo.email`.

### Tasks or projects not appearing

**Possible Causes**:
1. You are seeing only assigned work by default.
2. The project is not assigned to you and contains no open tasks assigned to you.
3. The task is complete and moved to **Completed Tasks**.
4. Sheet columns are wrong or missing.
5. Cache is stale.

**Solutions**:
- Check `Assignments` rows for your `User_ID`.
- Check whether the task status is `Complete`.
- Refresh the browser.
- Check Apps Script logs for errors.

### Cannot create a task

**Possible Causes**:
1. **Task Title** is blank.
2. No assignee was selected under **Assigned To**.
3. You selected a user outside your permitted reporting tree.
4. The target project was deleted or the `Project_ID` is invalid.

**Solutions**:
- Add a title.
- Select yourself or an allowed report as assignee.
- Ask a manager/admin to adjust `Manager_ID` values if permissions are wrong.

### Email notifications not sending

**Possible Causes**:
1. `script.send_mail` scope was not authorized.
2. User disabled the relevant notification in **Settings**.
3. Recipient email is invalid.
4. Apps Script daily email quotas were reached.

**Debug**:
- Check Apps Script **Executions** logs.
- Confirm notification settings.
- Confirm `Users.Email` values are valid.

### SOAR Assistant says it is not configured

**Cause**: Script Property `GEMINI_API_KEY` is missing.

**Solution**:
1. Open Apps Script **Project Settings**.
2. Add Script Property `GEMINI_API_KEY`.
3. Save and retry the chat.

### "You do not have permission to access this file"

**Cause**: Wrong deployment URL, deleted Apps Script project, or missing access to the spreadsheet/script.

**Solution**:
1. Verify you have edit access to the Google Sheet.
2. Open **Extensions** → **Apps Script** from the correct sheet.
3. Deploy a fresh web app.
4. Use the new URL.

### Slow performance / high latency

**Causes**:
1. Large Google Sheets data volume.
2. Many concurrent users.
3. Rapid writes causing frequent cache invalidation.
4. Apps Script quotas or cold starts.

**Solutions**:
1. Archive old completed projects/tasks if sheets grow large.
2. Batch operations when possible.
3. Avoid unnecessary full reloads.
4. Review [Caching Strategy](#caching-strategy).

### Mention extraction not working

**Problem**: A typed mention is not recognized or notified.

**Causes**:
1. Mentions must use handles like `@jane` or `@first.last`; display names with spaces are not the backend mention format.
2. The user is not in the `Users` sheet.
3. The mentioned user disabled **Comments and mentions**.

**Solution**:
- Use the `@` suggestion dropdown when writing the comment.
- Ensure the user exists in SOAR.
- Check notification settings.

### Permissions error: "Cannot assign task to this user"

**Cause**: You selected an assignee outside your reporting tree.

**Why**: Task assignment permissions allow:
- yourself;
- your direct reports;
- indirect reports below your direct reports.

**Solution**:
- Assign the task to yourself or someone in your reporting tree.
- Ask an admin to update `Manager_ID` values.
- Have the appropriate manager create or edit the task.

### Recurring task didn't create its next occurrence

**Possible Causes**:
1. No daily time-driven trigger is installed for `runDailyTriggers()` (which calls `processRecurringTasks()`).
2. The `Recurrence_Rule`, `Recurrence_Interval`, or `Recurrence_End_Date` columns are missing from `Tasks`.
3. The task's due date hasn't arrived yet.
4. `Recurrence_End_Date` has already passed, so the series intentionally ended.

**Solutions**:
- Add the trigger described in [Time-Driven Triggers](#time-driven-triggers).
- Verify the exact column headers exist on `Tasks`.
- Check Apps Script **Executions** logs for `runDailyTriggers` and `processRecurringTasks`.

### Generated IDs reset or duplicated IDs

**Cause**: Script Properties counter corruption or manual sheet edits.

**Workaround**:
1. Open Apps Script editor.
2. Open a temporary function or console context.
3. Delete affected ID counter properties, for example:
   ```javascript
   PropertiesService.getScriptProperties().deleteProperty('soar_next_id:Users:U');
   PropertiesService.getScriptProperties().deleteProperty('soar_next_id:Projects:P');
   PropertiesService.getScriptProperties().deleteProperty('soar_next_id:Tasks:T');
   PropertiesService.getScriptProperties().deleteProperty('soar_next_id:Subtasks:S');
   PropertiesService.getScriptProperties().deleteProperty('soar_next_id:Comments:C');
   PropertiesService.getScriptProperties().deleteProperty('soar_next_id:Agendas:A');
   ```
4. The next mutation re-seeds from existing sheet IDs.

---

## Support & Contributing

### Reporting Issues

Found a bug? Have a feature request?
1. Check [Troubleshooting](#troubleshooting) first.
2. Open an issue on [GitHub](https://github.com/nathanwiggins/soar/issues).
3. Include steps to reproduce, expected vs actual behavior, browser/OS, and relevant logs.

### Contributing

To add a feature or fix a bug:
1. Fork the repository.
2. Create a feature branch: `git checkout -b feature/my-feature`.
3. Make changes following [Code Style & Conventions](#code-style-conventions).
4. Test end-to-end in a deployed Apps Script app.
5. Update this README if behavior changes.
6. Update [Tutorial.html](Tutorial.html) if assistant-facing guidance changes.
7. Submit a pull request with a description of changes.

---

## License

Soar is provided as-is for educational and professional use within Google Workspace environments.

---

## Credits

Built by RAT using Google Apps Script, Vue.js, and Tailwind CSS.
