---
title: Pump Station Upgrade
document_number: EX-1004
marking_category: General
distribution_statement: Project team only
point_of_contact: Sam Example, 555-0100
cage_code: 0EX00
copyright_year: '2026'
revisions:
  - revision: '000'
    date: 03/02/2026
    authorization: N/A
    change: Initial release
  - revision: '001'
    date: 12/18/2026
    authorization: CCB-12
    change: Added the port and code appendices
---

# Introduction

This made-up report describes a pump station upgrade. It is written for the sample posted template, so it tries the things that differ from the bundled templates: captions numbered by chapter, appendices with a title and lettered chapters, and the revision record.

The pumps are listed in [@pump-ratings], and the site is shown in [@request-handoff]. The ports are in [@port-list], and the rules for them in [@firewall-rules].

## Scope

The upgrade covers:

- the pumps and their controls
- the network ports they use

To bring a pump into service:

1. Stop the pump.
2. Apply the new settings.
3. Start the pump and watch it for one hour.

| Pump | Rating | Location |
| --- | --- | --- |
| P-101 | 40 kW | North hall |
| P-102 | 55 kW | South hall |
Table: Pump ratings

![Request handoff](../assets/request-handoff.png)
Figure: Request handoff

# Design

Each table in this chapter is numbered 2‑1, 2‑2, and the count starts again in the next chapter. [@valve-settings] follows [@control-modes].

| Mode | Use |
| --- | --- |
| Manual | Maintenance |
| Automatic | Normal running |
Table: Control modes

| Valve | Setting |
| --- | --- |
| V-1 | Open |
| V-2 | Half open |
Table: Valve settings

# Supplementary Information

## Government Referenced Documents

| Document | Title |
| --- | --- |
| EX-1000 | Station overview |

## Abbreviations and Acronyms

| Abbreviation | Meaning |
| --- | --- |
| kW | Kilowatt |

## Revision Record

The changes in each release.

# Appendix: Port List

## Ports

Appendix tables are numbered by appendix chapter, so this one is A1‑1.

| Port | Use |
| --- | --- |
| 443 | Web |
| 502 | Pump controls |
Table: Ports in use

## Firewall

| Rule | Action |
| --- | --- |
| Allow 443 | Accept |
Table: Firewall summary

### Firewall rules

The rules are applied in order.

#### Rule order

Text at the fourth level, numbered A2.1.1.

# Appendix: Error Codes

## Codes

| Code | Meaning |
| --- | --- |
| E1 | Pump stalled |
Table: Error codes

### Clearing codes

Text.

# Appendix: Short Appendix

## Summary

Appendix C has four heading levels, from ## to #####.

### Detail

#### More detail

##### Deepest detail

Text.

# Appendix: Last Appendix

## Overview

The heading styles of appendix D name their list but not its level, so the converter writes the level on each heading.

### Second level

#### Third level

Text.
