# Edge trial, 2026-12-13

The Windows 11 lab VM ran PowerShell 7.7.1 and Edge 159. The original trial took 6.8 seconds, drew the flowchart template at 1345 × 785 CSS pixels and a small diagram at 168 × 146, and reported a syntax error at diagram line 2. All ten existing Edge processes remained and the temporary profile was removed. No managed PC has been tested.

The saved script combines the trial driver, helper, inputs and JavaScript, uses the vendored bundle and disables proxies on loopback. Run it with PowerShell 7 from a scratch directory. It writes mmd-1.png and mmd-2.png there. On a managed PC coordinate with IT security first. Check existing tabs before and after.
