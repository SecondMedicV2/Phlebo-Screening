# Phlebo Screening

- Production source is `SecondMedicV2/Phlebo-Screening`. The older `secondmedicofficial-byte/Phlebo-Screening` fork is not the source for the current custom domains.
- Both ad landing pages share `index.html`: `thyrocarejobs.in` uses the Meta pincode-first flow; `hiringphlebo.thyrocarejobs.in` and `/hiringphlebo/` use the Google form-first flow. Preserve these flows and lead attribution when changing presentation.
- Update both `.hero-photo` and `.mobile-photo` when replacing the recruitment photo. Keep asset paths rooted at `/assets/` so the Google subdirectory also works.
- This is a buildless static site. Check inline JavaScript syntax, local asset references, `git diff --check`, and the desktop/mobile page in a browser. Do not submit applications during UI checks; they send data to external services.
- Publish only when the user explicitly authorizes committing, pushing, merging, or deploying. The main site's GitHub Pages workflow builds `/hiringphlebo/`. `SecondMedicV2/hiringphlebo` mirrors the production source hourly or through its manual deployment workflow; verify both custom domains after an authorized release.
