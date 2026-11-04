-- XKT viewer: shared views.  "Paylaş" in the viewer stores what the page shows (the loaded files, the model tree
-- grouping, the group colours, the hidden components, the selection and the camera) as one JSON document under a
-- random token; the link /?share=<token> is the only way to it (no list of shares is kept per user: the owner
-- sends the link by e-mail or a messenger).  Any logged-in user with the link sees the view.
-- json, not jsonb: PostgreSQL 9.2 has only json (see 001-users.sql); the server never searches inside it.

CREATE TABLE IF NOT EXISTS shared_views (
    id          bigserial    PRIMARY KEY,
    token       varchar(40)  NOT NULL,
    owner_id    bigint       NOT NULL REFERENCES users (id) ON DELETE CASCADE,
    name        varchar(120) NOT NULL,
    view        json         NOT NULL,
    created_at  timestamptz  NOT NULL DEFAULT now(),
    CONSTRAINT shared_views_token_key UNIQUE (token)
);

COMMENT ON TABLE shared_views IS 'Views shared by link (/?share=<token>): files, grouping, colours, hidden components, camera.';
COMMENT ON COLUMN shared_views.view IS '{ files: [file ids], levels: [grouping keys], colors: { "#rrggbb": [component ids] }, hidden: [component ids], selected: [...], xray: bool, camera: { eye, look, up, projection } }';
