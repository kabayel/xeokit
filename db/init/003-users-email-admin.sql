-- XKT viewer: e-mail address and administrator flag of the users.
-- An administrator (is_admin) manages the users on /admin: creates them, enables / disables them, changes their
-- details and resets their password; the new password is e-mailed to the user's address (SMTP_* in .env).
-- (ADD COLUMN IF NOT EXISTS needs PostgreSQL 9.6: checked by hand, see 001-users.sql.)

DO $$
BEGIN
    IF NOT EXISTS (SELECT 1 FROM information_schema.columns WHERE table_schema = 'public' AND table_name = 'users' AND column_name = 'email') THEN
        ALTER TABLE users ADD COLUMN email varchar(255) NOT NULL DEFAULT '';
    END IF;
    IF NOT EXISTS (SELECT 1 FROM information_schema.columns WHERE table_schema = 'public' AND table_name = 'users' AND column_name = 'is_admin') THEN
        ALTER TABLE users ADD COLUMN is_admin boolean NOT NULL DEFAULT false;
    END IF;
END $$;

COMMENT ON COLUMN users.email IS 'Where the user name and password are sent when an administrator creates the user or resets the password.';
COMMENT ON COLUMN users.is_admin IS 'Administrators manage the users on /admin; they need not view models.';
