-- Follow-up reminders: the sender can tick an email off ("done") so it stops being suggested.
-- Unix epoch milliseconds when it was ticked off; NULL = still suggested.
ALTER TABLE messages ADD COLUMN follow_up_done_at INTEGER;
