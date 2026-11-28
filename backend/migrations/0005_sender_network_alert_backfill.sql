-- Sender detection by user agent now also requires the same network (ASN), because user
-- agents are shared by everyone on the same app or browser version.
ALTER TABLE sender_fingerprints ADD COLUMN asn INTEGER;

-- Emails that were already opened or clicked by a person before alerts existed must not
-- produce a "first open" alert on their next open.
UPDATE messages SET alerted_open_at =
  (SELECT MIN(o.opened_at) FROM opens o WHERE o.message_id = messages.id AND o.classification = 'human')
WHERE alerted_open_at IS NULL
  AND EXISTS (SELECT 1 FROM opens o WHERE o.message_id = messages.id AND o.classification = 'human');
UPDATE messages SET alerted_click_at =
  (SELECT MIN(c.clicked_at) FROM clicks c WHERE c.message_id = messages.id AND c.classification = 'human')
WHERE alerted_click_at IS NULL
  AND EXISTS (SELECT 1 FROM clicks c WHERE c.message_id = messages.id AND c.classification = 'human');
