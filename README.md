This is the server side of a schedule generator for my workplace.

Staff availability, restricted slots, and saved Excel schedules are stored as local files next to `server.js`:

- `staff_availability.json`
- `restricted_slots.json`
- `schedule.xlsx`

These used to live in an AWS S3 bucket so they would survive Heroku filesystem resets. For local development they are read and written on disk instead. Persistent remote storage can be wired back in later.
