-- Login sessions, so a server restart (or a hosting panel recycling the process) does not log everybody out.
-- The server keeps a memory cache in front of this table.
create table if not exists sessions (
  token      text primary key,
  user_id    integer not null references users(id) on delete cascade,
  expires_at timestamptz not null,
  created_at timestamptz not null default now()
);
create index if not exists sessions_user_idx on sessions(user_id);
create index if not exists sessions_expires_idx on sessions(expires_at);
