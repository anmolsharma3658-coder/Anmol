# Agents Guide

This file provides instructions and context for AI coding agents working in this repository.

## Repository Overview

This is Anmol's repository. Refer to `README.md` for high-level project details.

## General Guidelines

- Keep changes focused and minimal — prefer editing existing files over creating new ones.
- Write clear, descriptive commit messages.
- Do not commit build artifacts, secrets, or generated files unless they are explicitly tracked.
- Follow any existing code style and conventions present in the codebase.

## Git Workflow

- Work on the designated feature branch; never push directly to `main`.
- Commit and push incrementally with logical, atomic commits.
- Create or update a pull request after pushing changes.

## Testing

- Run any available test suites before marking a task complete.
- If no test suite exists, manually verify that the change behaves as expected.

## Secrets & Credentials

- Do not hard-code secrets or API keys.
- If credentials are required, ask the user to add them via the Cursor Dashboard (Cloud Agents > Secrets).
