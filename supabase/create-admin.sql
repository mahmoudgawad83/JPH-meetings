-- First-time setup: create the administrator login.
-- Replace the username, name, password (and e-mail) below, then Run in Supabase → SQL Editor.
select public.admin_create_user('admin', 'Administrator', 'CHANGE-ME-strong-password', 'admin', '', 'fr');
