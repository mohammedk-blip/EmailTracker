-- Security fix: "Sign in with Microsoft" used to attach a first sign-in to any account whose
-- self-editable `email` matched, so a member could set their own email to a colleague's address
-- and capture that colleague's sign-in. Matching now uses `invite_email`, which only an admin
-- can set (when adding a person) and which is cleared the moment it is used.
ALTER TABLE users ADD COLUMN invite_email TEXT;
CREATE UNIQUE INDEX IF NOT EXISTS idx_users_invite_email ON users (lower(invite_email)) WHERE invite_email IS NOT NULL;
