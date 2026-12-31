-- Chạy một lần trên Supabase trước khi cập nhật app.
ALTER TABLE public.student
    ADD COLUMN IF NOT EXISTS height numeric(5,1),
    ADD COLUMN IF NOT EXISTS weight numeric(5,1),
    ADD COLUMN IF NOT EXISTS endurance text,
    ADD COLUMN IF NOT EXISTS strength text,
    ADD COLUMN IF NOT EXISTS agility text,
    ADD COLUMN IF NOT EXISTS flexibility text;

COMMENT ON COLUMN public.student.endurance IS 'Sức bền - JSON text: test, rating';
COMMENT ON COLUMN public.student.strength IS 'Sức mạnh - JSON text: test, rating';
COMMENT ON COLUMN public.student.agility IS 'Độ linh hoạt - JSON text: test, rating';
COMMENT ON COLUMN public.student.flexibility IS 'Độ dẻo - JSON text: test, rating';
