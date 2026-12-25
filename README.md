# Canada job finder

Every 2 hours, looks for new business analyst, GTM engineer and AI growth jobs in Canada. It also looks for closely related titles (data analyst, solutions engineer, AI specialist and similar), marked "Related". After every check it emails you the new jobs with apply links, or says there are none, and attaches an Excel file of all open ones.

## Turn on the emails

1. **Gmail app password.** On your personal Google account, turn on 2-Step Verification. Then open https://myaccount.google.com/apppasswords, create one called `job finder`, and copy the 16 letters.
2. **Secrets.** In this repository, open Settings > Secrets and variables > Actions > New repository secret. Add:
   - `MAIL_USER`: your personal Gmail address
   - `MAIL_APP_PASSWORD`: the 16 letters
   - `MAIL_TO`: only if the emails should go to a different address
3. **Start.** Open the Actions tab > Email new jobs > Run workflow. In a few minutes you get an email titled "Your job alerts are on" with the Excel file attached.

## Good to know

- No email for several hours means a run failed or was delayed. If a run fails, GitHub shows a red cross in the Actions tab.
- GitHub can start a run late or skip one when it is busy, so some gaps are longer than 2 hours. Nothing is lost: the next run picks up everything new.
- Never put the app password in a file. To stop everything, delete the app password in your Google account.
- To get senior and manager jobs too, set `SKIP_SENIOR = False` in `mailer.py`.
- To change the titles, edit `ROLES`, `RELATED` and `JOBBANK_TERMS` in `mailer.py`.
- It does not read LinkedIn or Indeed.

Job data: employers' public job boards, [Job Bank](https://www.jobbank.gc.ca), [SimplifyJobs](https://github.com/SimplifyJobs), [coawp](https://github.com/coawp-com/Canadian-Tech-Internships-2027) (CC BY 4.0), [negarprh](https://github.com/negarprh/Canadian-Tech-Internships-2027), [fxtiion-sys](https://github.com/fxtiion-sys/canada-tech-internships).
