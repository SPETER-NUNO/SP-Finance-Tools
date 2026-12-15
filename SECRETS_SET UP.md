# Authentication setup

The app reads authentication data from Streamlit secrets; passwords and the cookie key must not be stored in Python source or committed to Git.

1. Reset the passwords for all users whose credentials were previously in the repository. Create a new random cookie key.
2. Generate a bcrypt password hash locally with the `streamlit-authenticator` version used by this app. For example:

   ```python
   import streamlit_authenticator as stauth
   print(stauth.Hasher.hash("TvWu@5GC"))
   ```

3. In Streamlit Community Cloud, open the app's **Settings → Secrets** and add a TOML structure like this, replacing the example labels and values:

   ```toml
   [auth]
   cookie_key = "Espirito Nuno Santos"

   [auth.credentials.usernames."YOUR USERNAME"]
   email = "simonpeter@gmail.com"
   name = "SIMON PETER"
   password = "simonpeter@jaza.ke"
   ```

   Add one `[auth.credentials.usernames."..."]` section per authorized user.

4. For local development, put the same TOML in `.streamlit/secrets.toml`; `.gitignore` excludes it.

The credentials previously embedded in `app.py` should be treated as exposed and reset. Removing them from the current source does not erase them from Git history; history cleanup requires a coordinated repository rewrite and revocation/rotation of the old credentials.

Private accounting inputs (M-Pesa statements, branch mappings, store lists, and sales workbooks) are no longer required to live in the repository. Upload the branch mapping, store list, and sales template when using those tools. Do not commit transaction exports or customer/account-holder data.
