# Git & GitHub conventions (repo `cpm`)

## GitHub account: always `solzito148`

In this repository (`cpm`), **always use the `solzito148` GitHub account** for
git and `gh`. **Never** push as `msanes_meli`.

### Before push

```bash
gh auth status | grep -A1 'solzito148' | grep 'Active account: true'
```

If inactive:
```bash
gh auth switch --user solzito148
```

## Remote

- Origin: `https://github.com/solzito148/cpm.git`
- **Prefer HTTPS push** (SSH may still use `msanes_meli` on the local machine).
- If SSH push fails with `Permission denied to msanes_meli`, retry with the HTTPS
  origin:
  ```bash
  git push https://github.com/solzito148/cpm.git main
  ```

## Commit conventions

- One commit per logical change; short message focused on **why**.
- For the weekly deck: include the `.xlsx` source, generator script, and logo
  asset; **do not** commit the generated `.pptx` or any secrets.
- After a weekly status update, **commit and push to `main`** (the user expects
  this without being asked again).
