-- XKT viewer: sharing saved views with chosen users, a note per view, thumbnails, a searchable list.
-- access 'link': any logged-in user with the link sees the view (the old behaviour, also of every view saved before
-- this file); 'users': only the owner and the recipients (shared_view_users) may open it or its thumbnail.
-- search_text: the name, note, the owner's display name and username, folded (lower case, I / İ / ı / i all made i,
-- by db/shared-views.mjs), a newline, then the relative paths of the view's files; the server searches it with LIKE.
-- Old rows start with '' and are filled once by the server at start (db/shared-views.mjs fillSearchPaths).
-- (ADD COLUMN IF NOT EXISTS needs PostgreSQL 9.6: checked by hand, see 001-users.sql.)

DO $$
BEGIN
    IF NOT EXISTS (SELECT 1 FROM information_schema.columns WHERE table_schema = 'public' AND table_name = 'shared_views' AND column_name = 'note') THEN
        ALTER TABLE shared_views ADD COLUMN note text NOT NULL DEFAULT '';
    END IF;
    IF NOT EXISTS (SELECT 1 FROM information_schema.columns WHERE table_schema = 'public' AND table_name = 'shared_views' AND column_name = 'access') THEN
        ALTER TABLE shared_views ADD COLUMN access varchar(10) NOT NULL DEFAULT 'link';
    END IF;
    IF NOT EXISTS (SELECT 1 FROM information_schema.columns WHERE table_schema = 'public' AND table_name = 'shared_views' AND column_name = 'search_text') THEN
        ALTER TABLE shared_views ADD COLUMN search_text text NOT NULL DEFAULT '';
    END IF;
    IF NOT EXISTS (SELECT 1 FROM information_schema.columns WHERE table_schema = 'public' AND table_name = 'shared_views' AND column_name = 'updated_at') THEN
        ALTER TABLE shared_views ADD COLUMN updated_at timestamptz NOT NULL DEFAULT now();
        UPDATE shared_views SET updated_at = created_at;          -- old rows: their last change was their creation
    END IF;
    IF NOT EXISTS (SELECT 1 FROM information_schema.columns WHERE table_schema = 'public' AND table_name = 'shared_views' AND column_name = 'file_count') THEN
        ALTER TABLE shared_views ADD COLUMN file_count int NOT NULL DEFAULT 0;
        -- old rows: count the files once (the list reads this column instead of parsing every view's JSON).
        -- view::json: some databases hold the column as jsonb, where json_typeof / json_array_length do not exist.
        UPDATE shared_views SET file_count = coalesce(CASE WHEN json_typeof(view::json -> 'files') = 'array' THEN json_array_length(view::json -> 'files') END, 0);
    END IF;
END $$;

-- the recipients of 'users' views (never the owner) and when each first opened it (null: unread, the toolbar counter)
CREATE TABLE IF NOT EXISTS shared_view_users (
    view_id    bigint       NOT NULL REFERENCES shared_views (id) ON DELETE CASCADE,
    user_id    bigint       NOT NULL REFERENCES users (id) ON DELETE CASCADE,
    shared_at  timestamptz  NOT NULL DEFAULT now(),
    opened_at  timestamptz,
    PRIMARY KEY (view_id, user_id)
);

-- the small screenshot of a view (320 x 200 JPEG, at most 200 KB)
CREATE TABLE IF NOT EXISTS shared_view_thumbs (
    view_id     bigint       PRIMARY KEY REFERENCES shared_views (id) ON DELETE CASCADE,
    image       bytea        NOT NULL,
    created_at  timestamptz  NOT NULL DEFAULT now()
);

DO $$
BEGIN
    IF NOT EXISTS (SELECT 1 FROM pg_indexes WHERE schemaname = 'public' AND indexname = 'shared_view_users_user_opened_idx') THEN
        CREATE INDEX shared_view_users_user_opened_idx ON shared_view_users (user_id, opened_at);
    END IF;
    IF NOT EXISTS (SELECT 1 FROM pg_indexes WHERE schemaname = 'public' AND indexname = 'shared_views_owner_updated_idx') THEN
        CREATE INDEX shared_views_owner_updated_idx ON shared_views (owner_id, updated_at);
    END IF;
END $$;

COMMENT ON COLUMN shared_views.note IS 'What the view shows, at least 20 characters for saves from 2026-11 on (older rows: empty).';
COMMENT ON COLUMN shared_views.access IS '''link'': any logged-in user with the link; ''users'': the owner and the rows of shared_view_users.';
COMMENT ON COLUMN shared_views.search_text IS 'Folded name, note, owner display name and username, a newline, then the relative file paths.';
COMMENT ON COLUMN shared_views.updated_at IS 'The last change of name, note or sharing.';
COMMENT ON COLUMN shared_views.file_count IS 'The number of files of the view, set when it is saved (the list does not parse the view).';
COMMENT ON TABLE shared_view_users IS 'Recipients of ''users'' views; opened_at null: not opened yet (counted on the Paylaşımlar button).';
COMMENT ON TABLE shared_view_thumbs IS 'One JPEG preview per view, served with the same access rule as the view.';
