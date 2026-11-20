# Deploy the Document Converter API on Render

This project keeps the existing Bolt/Vite React frontend and runs document processing on a separate Render Docker web service.

## 1. Deploy the backend

1. Push this project folder to a GitHub repository (or upload the ZIP contents to a repository).
2. In Render, create **New → Web Service** and connect the repository.
3. Select **Docker** as the runtime. Render will use the included `Dockerfile`.
4. Add these environment variables:
   - `FRONTEND_ORIGINS` = `https://professional-documen-b65k.bolt.host`
   - `MAX_FILE_SIZE` = `52428800`
5. Deploy. Render will provide a service URL such as `https://your-service.onrender.com`.
6. Test `https://your-service.onrender.com/api/health`. The JSON should report `status: "ok"` and both `libreOffice` and `poppler` as `true`.

## 2. Connect the Bolt frontend

In the Bolt project's environment variables, set:

`VITE_API_BASE_URL=https://your-service.onrender.com`

Replace the example URL with the actual Render URL, then rebuild/redeploy the Bolt frontend. Do not add a trailing slash.

If the Bolt project has a separate iframe deployment/domain, add that exact origin to Render's `FRONTEND_ORIGINS`, comma-separated.

## 3. Supported processing in this backend

- Images (JPG, PNG, WebP, TIFF) → PDF
- Images → editable DOCX containing the images
- Images → XLSX containing the images and filenames
- Images → PPTX slides
- PDF → JPG page images (a ZIP is returned when the PDF has multiple pages)
- Office/HTML documents → PDF, DOCX, XLSX, PPTX or HTML where LibreOffice supports the source/target pair
- Office/HTML documents → first-page JPG preview

Some conversions, especially PDF-to-Excel and PDF-to-PowerPoint, are inherently lossy or may not be supported by LibreOffice for every input. The API returns an error rather than pretending an unsupported conversion succeeded.

## 4. Notes

- Uploaded files are processed in temporary folders and removed after each request.
- Output files are stored in the service's temporary directory. For production use with frequent traffic or multiple instances, replace this with persistent object storage (such as S3 or Cloudinary) and add rate limiting/authentication.
- Render's free instances may sleep when idle, so the first request can take longer.
