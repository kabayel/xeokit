-- XKT viewer: the users who log in to the viewer (username + password).
-- Every file here is written to run again safely and for PostgreSQL 9.2 and later (hosting panels still ship old
-- servers: no identity columns, no jsonb, no "IF NOT EXISTS" on columns and indexes).  The viewer server applies
-- them all at every start, the install wizard applies them to an empty database (db/schema.mjs) and the
-- xkt-postgres container runs them once.
-- Passwords are never stored: the server keeps a scrypt hash (Node.js crypto.scrypt, no npm package needed)
-- as "scrypt$<salt hex>$<hash hex>" in password_hash.

CREATE TABLE IF NOT EXISTS users (
    id             bigserial    PRIMARY KEY,
    username       varchar(64)  NOT NULL,
    password_hash  varchar(255) NOT NULL,
    display_name   varchar(120) NOT NULL DEFAULT '',
    is_active      boolean      NOT NULL DEFAULT true,
    created_at     timestamptz  NOT NULL DEFAULT now(),
    last_login_at  timestamptz,
    CONSTRAINT users_username_format CHECK (username ~ '^[A-Za-z0-9._-]{3,64}$')
);

-- the username is unique regardless of case (Ali and ali are the same account)
DO $$
BEGIN
    IF NOT EXISTS (SELECT 1 FROM pg_indexes WHERE schemaname = 'public' AND indexname = 'users_username_lower_key') THEN
        CREATE UNIQUE INDEX users_username_lower_key ON users (lower(username));
    END IF;
END $$;

COMMENT ON TABLE users IS 'Viewer accounts: who may log in and share groupings / colourings with the others.';
COMMENT ON COLUMN users.password_hash IS 'scrypt$<salt hex>$<hash hex>, made by the viewer server; never the password itself.';
