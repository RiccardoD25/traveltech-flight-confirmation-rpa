# Week 4 Video Recording Guide

Target length: approximately 5–6 minutes. The detailed narration is also embedded in the PowerPoint speaker notes.

## Slide 1 — Introduction (35–45 seconds)

Introduce the TravelTech Solutions scenario and explain that the supplied Excel-and-email workflow contained intentional defects. State that the project corrected the business scenario, fixed the defects, produced a runnable reference implementation, and verified it with automated tests and a full dry run.

## Slide 2 — Flight confirmation process (40–50 seconds)

Explain the three stages: ingest the configured workbook, validate every booking, and prepare confirmations only for eligible confirmed passengers. Emphasize that the automation also writes processed, exception, and summary evidence.

## Slide 3 — Errors identified (50–60 seconds)

Describe the 22 defects grouped into five failure domains. Give representative examples such as placeholder paths, hard-coded ranges, unchecked values, insecure credentials, overwrite risk, and generic error handling. Explain the operational impact of each category.

## Slide 4 — Corrections and optimizations (55–65 seconds)

Contrast the original and corrected designs. Highlight configuration and schema checks, header-based mapping, row validation, `Decimal` arithmetic, duplicate detection, injected secrets, TLS, timeout and retry, timestamped output, dry-run mode, and structured logging.

## Slide 5 — Debugging method (45–55 seconds)

Walk through the evidence path: inspect and redesign, define the data contract, test high-risk boundaries, run the twelve-row integration file, and inspect all output sheets. Note that dry-run mode made the test safe because no live passenger email was sent.

## Slide 6 — Results and impact (50–60 seconds)

Report the evidence: five unit tests passed; twelve rows produced seven valid records and five exceptions; one duplicate was detected; all five eligible confirmations were prepared; and the confirmed value was $3,135.50. Clarify that the 0.167-second local run excludes network latency and is not a production service-level claim.

## Slide 7 — Conclusion and call to action (35–45 seconds)

Conclude that the workflow is aligned with the flight-confirmation scenario, testable, secure by design, and traceable. Point to the linked corrected script, report, and repository. Recommend an authorized sandbox SMTP test next, then invite feedback and questions about additional edge cases to test before production.

## Recording checklist

- Open the PowerPoint in presenter view so the notes are visible to you.
- Keep the camera at eye level with a clean background and good front lighting.
- Speak from the notes naturally instead of reading every sentence verbatim.
- Pause briefly between slides and vary pace around the key results.
- Verify microphone volume and screen readability with a short test recording.
- End by inviting questions and feedback.

