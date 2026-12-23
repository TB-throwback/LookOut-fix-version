# AI-Assisted Contributions

This project welcomes contributions created with the assistance of LLM coding tools. However, using LLM does not change the responsibilities or standards expected of contributors.

**The person operating the LLM tool is responsible for every line of code, every change and every claim submitted to this project.** LLM-generated output is not exempt from review, testing, licensing or the project's normal contribution requirements.

Our priorities are correctness, maintainability, security and making contributions straightforward for maintainers to review.

## 1. Contributor Responsibility

- Contributors are fully responsible for all code produced with LLM assistance, whether generated entirely by LLM or modified with LLM assistance.
- You must understand the code you submit and be able to explain why the changes are necessary and how they work.
- You must independently review LLM-generated output for correctness, unintended behaviour, regressions and unnecessary complexity.
- Do not submit code simply because an LLM tool suggested it or because it appears to work.
- LLM tools must never be treated as authoritative sources of technical information. Verify their claims against the actual code, documentation and tests.
- Do not attribute work, testing or verification to yourself or others when it has not actually been performed.

## 2. Small, Reviewable Contributions

Contributions must be submitted as small, logically separated and independently reviewable parcels of work.

- Each pull request should ideally address one clearly defined problem or introduce one focused improvement.
- Avoid large, LLM-generated changes that modify multiple unrelated areas of the project.
- Do not combine bug fixes, refactoring, formatting changes, dependency updates and new features into one contribution unless they are genuinely inseparable.
- Break larger tasks into smaller pull requests that can be reviewed, tested and merged independently.
- Avoid unnecessary rewrites of existing code when a targeted change will solve the problem.
- Do not introduce abstractions, dependencies or architectural changes without a clear justification.
- Keep generated changes consistent with the existing project structure, coding conventions and implementation patterns.

A large amount of generated code is not evidence of a better contribution. Maintainability and reviewability take precedence over the volume of code produced.

## 3. Bug Reports and Security Issues

AI-assisted bug discovery is welcome, but unverified findings are not useful contributions.

- Disclose the use of LLM when submitting AI-assisted bug or security reports.
- Independently reproduce and verify every reported issue before submitting it.
- Provide clear reproduction steps, expected behaviour and actual behaviour.
- Verify that the issue exists in the current project code rather than relying on LLM-generated assumptions.
- For security-sensitive findings involving TNEF decoding, MAPI properties or untrusted email attachments, take particular care to verify the impact.
- Write reports in your own words, based on what you have actually observed. Do not simply paste lengthy LLM-generated analysis.

Unverified or fabricated reports waste maintainer time and divert attention from genuine issues.

## 4. Code Quality and Testing

AI-assisted contributions must meet exactly the same quality standards as manually written contributions.

- Follow existing project conventions and write clear, maintainable code.
- Keep changes consistent with the existing Thunderbird extension architecture.
- Include appropriate tests or test cases for new functionality and bug fixes.
- Pay particular attention to TNEF parsing, MAPI property decoding, attachment extraction and iCalendar/vCard conversion.
- Ensure that changes do not introduce regressions in existing functionality.
- Run the available project checks and tests before submitting a pull request.
- If testing was not possible, explain why. Never claim that code was tested, built or verified when it was not.

LLM-generated code that cannot be understood, reviewed or adequately tested should not be submitted.

## 5. Licensing and Code Provenance

Contributors are responsible for ensuring that all submitted material can legally be distributed as part of this project.

- Ensure that submitted code is original or appropriately licensed for inclusion in the project.
- Do not copy code from other projects, repositories or sources without verifying its licensing and compatibility.
- Check LLM-generated code for recognisable copied or otherwise restricted material.
- Do not assume that LLM-generated code is automatically free of copyright or licensing restrictions.
- Contributions must comply with the project's existing licence and distribution requirements.
- Do not allow an LLM tool to invent copyright notices, authorship claims or licensing information.

These requirements apply equally to manually written and AI-assisted contributions.

## 6. LLM Disclosure Requirements

Contributors must disclose the use of LLM tools when submitting AI-assisted contributions. Transparency helps maintainers understand how changes were produced and assess the level of human review and verification performed.

Disclosure should be included in the pull request description. A simple statement is sufficient; contributors are not required to provide conversation transcripts or private prompts.