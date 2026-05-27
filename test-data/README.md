# Test Data for Dashboard and Batch

This folder contains ready-to-use sample data for the app.

## Files

- `dashboard_feedback_examples.csv`
  - Use for importing or manually testing dashboard analytics and sentiment distribution.
  - Includes expected sentiment labels and confidence ranges to compare with model output.

- `batch_feedback_lines.txt`
  - One feedback message per line.
  - Copy/paste directly into the batch analysis textarea.

## Suggested test flow

1. Log in to the app.
2. Open **Dashboard** and test with a few rows from the CSV.
3. Open **Analyse Batch** and paste the TXT file content.
4. Compare returned labels with `expected_sentiment` in the CSV for quick sanity checks.
