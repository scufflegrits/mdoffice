---
title: Service request guide
release: 1.0
marking: Example
document_number: 000123
prepared_by: Morgan Lee
approved_by: Robin Chen
---
# Overview

For routes, see [@routes] and [@review-route]. For exceptions, see [@codes], [@retries] and [@retry-codes].

See [@approval-record], [@escalation-contact] and [@retry-limit].

## Processing

### Verification

#### Authorization

##### Evidence

###### Audit history

####### Approval record

Record the approver and date.

<!-- pagebreak -->

# Intake

Record the request.

# Review

Check the request.

# Completion

Notify the requester.

| State | Owner |
| --- | --- |
| Open | Analyst |
Table: Request ownership

# Appendix: Routes

## Review process

### Exceptions

#### Late requests

##### Escalation

###### Duty roster

####### Escalation contact

Notify the duty manager.

![Review route](assets/request-handoff.png)
Figure: Review route

| State | Action |
| --- | --- |
| Active | Review |
Table: Review steps

# Appendix: Codes

## Retries

### Timing

#### Delays

##### Backoff

###### Retry policy

####### Retry limit

Wait ten minutes before retrying.

| Code | Action |
| --- | --- |
| 10 | Retry |
Table: Retry codes

![Exception route](assets/exception-route.png)
Figure: Exception route
