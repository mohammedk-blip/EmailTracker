-- Whether the sent email carries a tracking image, so opens can be detected.
-- 1 for everything the add-in sends (it always inserts the image). Emails Claude prepared before
-- prepare_tracked_email started adding the image had none, so they are set to 0.
ALTER TABLE messages ADD COLUMN opens_tracked INTEGER NOT NULL DEFAULT 1;
UPDATE messages SET opens_tracked = 0 WHERE source = 'claude';
