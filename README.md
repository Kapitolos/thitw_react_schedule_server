This is the server side of a schedule generator for my workplace.

Staff availability, restricted slots, and saved Excel schedules are stored in the S3 bucket `thitwstaffinfo` (region `ca-central-1`) when AWS credentials are set:

- `staff_availability.json`
- `restricted_slots.json`
- `schedule.xlsx`

Copy `.env.example` to `.env` and fill in `AWS_ACCESS_KEY_ID` and `AWS_SECRET_ACCESS_KEY`. If those keys are missing, the server reads and writes the same files on disk for local development.
