---
title: Regional escalation paths
release: 1.0
marking: Example
---

# Escalation register

Start with [@intake-route] and [@intake-owners]. Use [@north] for daytime calls and [@south] for overnight calls.

Compare [@north-owners], [@north-backups] and [@south-owners]. See [@north-route] and [@south-route].

![Standard intake](assets/request-handoff.png)
Figure: Intake route

| Queue | Owner |
| --- | --- |
| New | Coordinator |
Table: Intake owners

# Appendix: North

## Daytime coverage

![Daytime review](assets/request-handoff.png)
Figure: North route

| Queue | Owner |
| --- | --- |
| Day | Analyst |
Table: North owners

| Queue | Backup |
| --- | --- |
| Day | Supervisor |
Table: North backups

# Appendix: South

## Overnight coverage

![After-hours review](assets/exception-route.png)
Figure: South route

| Queue | Owner |
| --- | --- |
| Night | Duty manager |
Table: South owners
