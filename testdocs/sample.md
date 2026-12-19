---
title: Service Request Intake
release: 1.0
marking: Internal Use Only
---

# Request intake

The operations desk logs incoming service requests, checks that each request contains enough information for review, and assigns accepted requests to a named owner.

## Intake handoff

Use the handoff below for new requests. The intake coordinator records the request before a reviewer checks it.

![The request moves from intake to review and then assignment](assets/request-handoff.png)
Figure: Standard request handoff

## Intake responsibilities

| Role | Responsibility | Record to update |
| --- | --- | --- |
| Intake coordinator | Log the request and acknowledge receipt | Intake register |
| Reviewer | Confirm required information and flag gaps | Review checklist |
| Assigned owner | Accept the handoff and plan the next action | Work queue |
Table: Responsibilities during request intake

The reviewer completes the checklist before changing the request status to Ready for assignment.

<!-- pagebreak -->

# Exception handling

A request with missing information remains in review. Ask the requestor for the specific item needed and record the response in the intake register.

## Exception route

![The reviewer flags the gap, requests the missing detail, and resumes review](assets/exception-route.png)
Figure: Route for an incomplete request

## Status decisions

| Condition | Status | Next action |
| --- | --- | --- |
| Required information is missing | Awaiting details | Contact the requestor |
| Required information is received | In review | Verify the response |
| Review is complete | Ready for assignment | Route to an owner |
Table: Status decisions for incomplete requests

Before closing the exception, record who verified the update and when the review resumed.

## Reopen a closed request

Note: Only an intake coordinator can reopen a request.

1. Find the request in the closed queue.

   > tracker find --status closed --id REQ-1042

   The result looks like this:

   ```text
   REQ-1042  closed  2026-11-30  Service Request Intake
   ```

2. Reopen it and add a reason.
   1. Choose **Reopen**.
   2. Type the reason the request is being reopened.

3. Check that the status shows *In review*, as listed in [@status-decisions-for-incomplete-requests].

   Warning: A reopened request keeps its original due date. Agree a new date with the requestor.

Before you finish, check that:

- [x] The reason is recorded
- [ ] The requestor has been told
