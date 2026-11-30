-- Run in the CURRENT project's SQL editor before deploying the R05.105 export change.
-- Adds one nullable timestamp. Rows keep null until their next R05.105 save.
begin;

alter table public.products
  add column if not exists new_promaxx_updated_at timestamptz;

comment on column public.products.new_promaxx_updated_at is
  'When new_promaxx_price was last saved from an R05.105 calculation upload.';

notify pgrst, 'reload schema';
commit;
