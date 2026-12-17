# ResearchDesk

ResearchDesk is an academic research workspace built with React, Vite and Supabase.

## Included
- Email/password authentication
- Private, per-user Supabase storage
- Academic project creation and project brief
- Research link collection with provenance-preserving URLs
- Uploads for writing samples, PDFs, DOCX and photographs
- Basic structural analysis of extracted writing samples
- Photograph ordering
- Searchable institutional format library with verification labels
- Editable manuscript drafts and saved versions
- Word and PDF export

## Setup
1. Install dependencies with `npm install`.
2. Set `VITE_SUPABASE_URL` and `VITE_SUPABASE_PUBLISHABLE_KEY`.
3. Run `npm run dev`.

The Supabase publishable key is intended for browser use. Database tables and storage are protected by row-level security policies.

## Important limitations
The current build does not claim to crawl/read external source URLs or provide AI-generated research. Source URLs are saved for student review. AI generation, automated source retrieval, citation verification and full institutional typesetting require a separate implementation phase and an explicitly configured model/provider. Format records marked unverified are not official institutional guidance.
