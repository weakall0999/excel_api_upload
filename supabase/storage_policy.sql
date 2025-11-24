-- SQL: Allow anonymous uploads only to excel-uploads bucket
CREATE POLICY "allow anonymous uploads"
ON storage.objects
FOR INSERT
TO public
WITH CHECK (bucket_id = 'excel-uploads');
