import { createClient } from '@supabase/supabase-js'
export const supabase = createClient(
  'https://psvvrtjjxzrxcuswbhyv.supabase.co',
  'eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6InBzdnZydGpqeHpyeGN1c3diaHl2Iiwicm9sZSI6ImFub24iLCJpYXQiOjE3NjkwNTAxMjMsImV4cCI6MjA4NDYyNjEyM30.JnYwKVoz7wSSGZsHyO0lpyLYd_oQJabgia3-elZ2qJk'
)