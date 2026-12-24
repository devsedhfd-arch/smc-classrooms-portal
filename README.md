# SMC Classrooms Portal, DEA Hafizabad

Heads of 65 schools report the money and physical progress of additional classrooms built through SMCs. The three DEO offices check each report and either verify it with a name and signature or return it. When every school of an office is verified, that DEO signs and prints one consolidated list.

- `index.html`: the portal page, served by GitHub Pages
- `apps-script/`: the Google Apps Script backend. Put the ID of the private Google Sheet in `Code.gs` (`SHEET_ID`)

The Google Sheet has three tabs: Data, DEO Logins and Signatures. Keep it private: it holds the DEO PINs and signatures. Never add it to this repository.

After changing `apps-script/`, open Deploy, Manage deployments, Edit, New version, so the link stays the same.
