EMEKEL WRITER - how to get it on your phone

1. Upload this whole folder to any HTTPS host (GitHub Pages, Netlify or Cloudflare Pages are free).
   Opening index.html straight from a file manager will not work: browsers block modules and offline mode for local files.
2. Open the site in Chrome on your phone, then menu > Install app (or tap Install app in the sidebar).
   It opens full-screen from your home screen and works offline.
3. For a real APK: go to pwabuilder.com, enter your site address, choose Android and download the package.
   It wraps this same app, so opening files and exporting DOCX behave exactly as in Chrome.
4. After changing any file, raise CACHE_NAME in sw.js (emekel-writer-02 to 03) so phones update.
