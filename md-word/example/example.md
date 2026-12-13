---
title: Request Tracker Installation Guide
document_number: DOC-0001
marking: Example Only
status: draft
signatures:
  - role: Prepared by
    name: Example Author
  - role: Approved by
    name: Example Approver
revisions:
  - revision: "A"
    date: 2026-03-02
    affected: All
    change: Initial release
    author: Example Author
  - revision: "B"
    date: 2026-12-12
    affected: ["@install-the-server", "@error-codes"]
    change: Updated the installation steps and added error codes
    author: Example Author
---

<!-- word-exclude-begin -->

# Contents

- [1 Introduction](#1-introduction)
  - [1.1 Who should read this](#11-who-should-read-this)
  - [1.2 Text formatting](#12-text-formatting)
- [2 Before you begin](#2-before-you-begin)
  - [2.1 Network ports](#21-network-ports)
  - [2.2 Server size](#22-server-size)
  - [2.3 Checklist](#23-checklist)
- [3 Install the server](#3-install-the-server)
  - [3.1 Install the software](#31-install-the-software)
  - [3.2 Configure the service](#32-configure-the-service)
- [4 How requests move](#4-how-requests-move)
  - [2026 request volumes](#2026-request-volumes)
- [Appendix A: Error Codes](#appendix-a-error-codes)
  - [A.1 Codes and fixes](#a1-codes-and-fixes)
  - [A.2 Codes by type](#a2-codes-by-type)
- [Appendix B: Other Routes](#appendix-b-other-routes)

<!-- word-exclude-end -->

# 1 Introduction

This guide explains how to install Request Tracker, a made-up program. It is also a working example: compare this Markdown file with the Word document it produces to see how each part is written.

A paragraph can run over several lines in the Markdown file.
The lines are joined in Word,
and a blank line starts a new paragraph.

## 1.1 Who should read this

This guide is for the people who install and look after the server. If you only need the error codes, go to [@error-codes].

## 1.2 Text formatting

Text can be **bold**, *italic*, ~~struck out~~ or `code`. Use code for file names such as `tracker.conf`, and **bold** for buttons and menus. For background, see the [example website](https://example.com).

Some characters need care, and should look the same in Word: 5 < 10, R&D, "quoted text", it's, 20 °C, and C:\Tracker\logs. To show an asterisk instead of using it for italics, write \*like this\*.

End a line with a backslash to start a new line in the same paragraph, as in an address:

Request Tracker Support\
100 Example Street\
Anytown

Bullets can have more than one level:

- Server
  - Application
  - Database
    - Daily backup
- Workstation, with a longer description that continues
  on an indented second line
- Any current web browser

# 2 Before you begin

## 2.1 Network ports

Open the ports in [@required-ports] before you start [@install-the-server].

| Port | Purpose | Required |
| :--- | :--- | :---: |
| 443 | Web access | Yes |
| 5432 | Database, *internal only* | Yes |
| 25 | Email alerts | No |
Table: Required ports

## 2.2 Server size

The columns in [@server-sizes] show each kind of alignment.

| Size | Suited to | Status | Memory (GB) |
| :--- | --- | :---: | ---: |
| Small | Up to 50 people | **Tested** | 8 |
| Medium | Up to 500 people | **Tested** | 32 |
| Large | More than 500 people, spread across several sites that each need their own copy of the data | Planned | 128 |
Table: Server sizes

A cell can be empty, contain code, or show a vertical bar:

| Setting | Example | Notes |
| --- | --- | --- |
| Log file | `tracker.log` | |
| Filter | open \| closed | Either value |
Table: Optional settings

## 2.3 Checklist

- [ ] The server has a fixed address
- [ ] The ports are open
- [x] This guide has been downloaded

<!-- pagebreak -->

# 3 Install the server

## 3.1 Install the software

1. Check that the old service is stopped.

   > systemctl stop tracker
   > systemctl status tracker

2. Copy the files and list them.

   > cp -r ./tracker/* "/opt/request tracker/"
   > ls -l /opt | grep tracker > files_found.txt

   The result should look like this:

   ```text
   drwxr-xr-x  5 root root  4096 Dec 12 09:00 request tracker
   ```

3. Create the database.
   1. Open the database tool.
   2. Create a database named `tracker`.
   3. Close the tool.

4. Start the service.

   > systemctl start tracker

5. Open the page in a browser, and check that:
   - the sign-in box appears
   - the version number is at the bottom

Note: The first start can take a few minutes.

## 3.2 Configure the service

Caution: Changing the port disconnects everyone who is signed in.

Warning: Back up the configuration file before you change it. A mistake can stop the service from starting.

### 3.2.1 Change the port

1. Open `tracker.conf`.
1. Change the port, then save the file.

   ```ini
   [server]
   port = 443
   name = "Request Tracker"
   ```

1. Restart the service.

   > systemctl restart tracker

### 3.2.2 Check the result

If the page does not open, compare the port with [@required-ports] and look up the message in [@code-meanings].

# 4 How requests move

Each request follows the route in [@normal-route].

![A request moves from intake to review and then to an owner](images/request-handoff.png)
Figure: Normal route

When details are missing, the reviewer follows [@missing-details-route] instead.

## 2026 request volumes

This heading starts with a year, not a section number, so the year stays in Word.

# Appendix A: Error Codes

## A.1 Codes and fixes

| Code | Meaning | Fix |
| ---: | --- | --- |
| 100 | The port is in use | See [@configure-the-service] |
| 200 | The database is missing | Repeat step 3 of the installation |
Table: Code meanings

## A.2 Codes by type

### A.2.1 Network

Codes 100 to 199 are network errors.

### A.2.2 Database

Codes 200 to 299 are database errors.

# Appendix B: Other Routes

![The reviewer flags the gap, asks for the detail and resumes the review](images/exception%20route.png)
Figure: Missing details route

Type | Owner
--- | ---
Missing details | Reviewer
Wrong team | Coordinator
Table: Who handles each route
