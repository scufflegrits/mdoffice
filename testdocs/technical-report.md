---
title: Service desk handover review
release: 2.10
marking: Training example
document_number: OPS-0042
prepared_by: Morgan Lee
approved_by: Robin Chen
---

# Decision

Keep the 15-minute overlap between shifts for another month. During the June pilot, requests without an owner at shift change fell from **18 to 6** across two sites. The sample covers two weeks before the change and two weeks after it. The sites handled the same number of requests in each period.

The remaining six cases all arrived after the evening intake queue closed. Assign the duty manager as the overnight contact and measure the result separately.

## What changed

Previously the outgoing coordinator posted a queue summary and signed off. Now the incoming reviewer accepts each open request by name before the coordinator leaves. See [@handover-sequence] and [@regional-results].

![The coordinator logs a request and a reviewer assigns it to an owner](assets/request-handoff.png)
Figure: Handover sequence

## Measurement

Count a request once if it has no named owner at the 15:00 snapshot. Exclude cancelled requests. The duty roster in [@coverage-record] identifies the reviewer on duty.

<!-- landscape-begin -->

| Site | May requests | May unassigned | May rate | June requests | June unassigned | June rate | Change |
| :--- | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| East | 120 | 12 | 10% | 120 | 3 | 2.5% | −7.5 points |
| West | 80 | 6 | 7.5% | 80 | 3 | 3.75% | −3.75 points |
| **Total** | **200** | **18** | **9%** | **200** | **6** | **3%** | **−6 points** |
Table: Regional results

<!-- landscape-end -->

# Shift procedure

1. Export the open queue at 14:45.
2. Review requests with an empty `owner` field.
   - Assign routine cases to the incoming reviewer.
   - Route exceptions using [@exception-decisions].
3. Compare the 15:00 snapshot with the acceptance log.

Note: When the export is late, record the actual capture time. Keep the original file for comparison.

## Verification

For each accepted case, the queue export should contain a record like the following.

```json
{"case": "REQ-1042", "owner": "East desk", "accepted": "14:52"}
```

- [x] Both sites supplied a baseline export.
- [x] Both sites verified the June counts.
- [ ] Review the overnight pilot after four weeks.

## Follow-up

The service owner will compare the next four weekly snapshots. Reopen the staffing decision if the unassigned rate exceeds 3% for two consecutive weeks.

# Appendix: Coverage record

## Shift contacts

| Site | Outgoing coordinator | Incoming reviewer | Overlap |
| --- | --- | --- | --- |
| East | Morgan Lee | Alex Patel | 14:45–15:00 |
| West | Robin Chen | Sam Rivera | 14:45–15:00 |
Table: Shift assignments

# Appendix: Exception handling

## Missing details

![The reviewer asks for missing details before resuming the review](assets/exception-route.png)
Figure: Exception review

| Condition | Next owner | Evidence to retain |
| --- | --- | --- |
| Incomplete request | Intake coordinator | Request for clarification |
| Closed queue | Duty manager | Time and escalation receipt |
Table: Exception decisions
