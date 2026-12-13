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
    affected: ["@install-server", "@error-codes"]
    change: Updated the installation steps and added error codes
    author: Example Author
---

<!-- word-exclude-begin -->

# Contents

- [Introduction](#introduction)
  - [Who should read this](#who-should-read-this)
  - [Text formatting](#text-formatting)
- [Before you begin](#before-you-begin)
  - [Network ports](#network-ports)
  - [Server size](#server-size)
  - [Checklist](#checklist)
- [Install the server](#install-the-server)
  - [Install the software](#install-the-software)
  - [Configure the service](#configure-the-service)
- [How requests move](#how-requests-move)
- [Appendix: Error Codes](#appendix-error-codes)
  - [Codes and fixes](#codes-and-fixes)
  - [Codes by type](#codes-by-type)
- [Appendix: Other Routes](#appendix-other-routes)

<!-- word-exclude-end -->

# Introduction <!-- name: introduction -->

This guide explains how to install Request Tracker, a made-up program. It is also a working example: compare this Markdown file with the Word document it produces to see how each part is written.

A paragraph can run over several lines in the Markdown file.
The lines are joined in Word,
and a blank line starts a new paragraph.

## Who should read this

This guide is for the people who install and look after the server. If you only need the error codes, go to [@error-codes].

## Text formatting <!-- name: text-formatting -->

Text can be **bold**, *italic* or `code`. Use code for file names such as `tracker.conf`, and **bold** for buttons and menus. For background, see the [example website](https://example.com).

Some characters need care, and should look the same in Word: 5 < 10, R&D, "quoted text", it's, 20 °C, and C:\Tracker\logs. To show an asterisk instead of using it for italics, write \*like this\*.

Bullets can have more than one level:

- Server
  - Application
  - Database
    - Daily backup
- Workstation, with a longer description that continues
  on an indented second line
- Any current web browser

# Before you begin <!-- name: before-you-begin -->

## Network ports

Open the ports in [@required-ports] before you start [@install-server].

| Port | Purpose | Required |
| :--- | :--- | :---: |
| 443 | Web access | Yes |
| 5432 | Database, *internal only* | Yes |
| 25 | Email alerts | No |
Table: Required ports <!-- name: required-ports -->

## Server size

The columns in [@server-sizes] show each kind of alignment.

| Size | Suited to | Status | Memory (GB) |
| :--- | --- | :---: | ---: |
| Small | Up to 50 people | **Tested** | 8 |
| Medium | Up to 500 people | **Tested** | 32 |
| Large | More than 500 people, spread across several sites that each need their own copy of the data | Planned | 128 |
Table: Server sizes <!-- name: server-sizes -->

A cell can be empty, contain code, or show a vertical bar:

| Setting | Example | Notes |
| --- | --- | --- |
| Log file | `tracker.log` | |
| Filter | open \| closed | Either value |
Table: Optional settings

## Checklist

- [ ] The server has a fixed address
- [ ] The ports are open
- [x] This guide has been downloaded

<!-- pagebreak -->

# Install the server <!-- name: install-server -->

## Install the software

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

Note: The first start can take a few minutes.

## Configure the service <!-- name: configure-service -->

Caution: Changing the port disconnects everyone who is signed in.

Warning: Back up the configuration file before you change it. A mistake can stop the service from starting.

### Change the port

1. Open `tracker.conf`.
2. Change the port, then save the file.

   ```ini
   [server]
   port = 443
   name = "Request Tracker"
   ```

3. Restart the service.

   > systemctl restart tracker

### Check the result

If the page does not open, compare the port with [@required-ports] and look up the message in [@error-code-list].

# How requests move

Each request follows the route in [@normal-route].

![A request moves from intake to review and then to an owner](images/request-handoff.png)
Figure: Normal route <!-- name: normal-route -->

When details are missing, the reviewer follows [@missing-details-route] instead.

# Appendix: Error Codes <!-- name: error-codes -->

## Codes and fixes

| Code | Meaning | Fix |
| ---: | --- | --- |
| 100 | The port is in use | See [@configure-service] |
| 200 | The database is missing | Repeat step 3 of the installation |
Table: Error codes <!-- name: error-code-list -->

## Codes by type

### Network

Codes 100 to 199 are network errors.

### Database

Codes 200 to 299 are database errors.

# Appendix: Other Routes <!-- name: other-routes -->

![The reviewer flags the gap, asks for the detail and resumes the review](images/exception%20route.png)
Figure: Route when details are missing <!-- name: missing-details-route -->

Type | Owner
--- | ---
Missing details | Reviewer
Wrong team | Coordinator
Table: Who handles each route
