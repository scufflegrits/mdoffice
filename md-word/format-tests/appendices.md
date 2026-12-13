---
title: Service request guide
release: 1.0
marking: Example
---
# Overview

For routes, see [@routes] and [@review-route]. For exceptions, see [@codes], [@retries] and [@retry-codes].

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

![Review route](../assets/request-handoff.png)
Figure: Review route

| State | Action |
| --- | --- |
| Active | Review |
Table: Review steps

# Appendix: Codes

## Retries

### Timing

Wait ten minutes before retrying.

| Code | Action |
| --- | --- |
| 10 | Retry |
Table: Retry codes

![Exception route](../assets/exception-route.png)
Figure: Exception route
