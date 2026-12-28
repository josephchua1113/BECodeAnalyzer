---
name: commit
description: Commit the changes in the CodeAnalyzer repo and push them to GitHub, keeping the Bitbucket token and scan results out. Use whenever asked to commit, push, or save the code; a commit is always pushed too.
---

# Commit and push to GitHub

This skill lives in the repo it is for, at `.claude/skills/commit/`. The remote is `origin` (GitHub over SSH) and the branch is `main`. Run every command from the repo's top folder.

"Commit" always means commit and push, and asking for it is the approval for both. Don't ask again unless a step below says to stop. Skip the push only if the user says not to push.

## Where to run

Run git on the user's own computer, where the repo and its SSH key are. In a cloud session, use a session on their device (Remote Control) for the repo's folder. Don't clone the repo elsewhere or copy keys or tokens off the computer.

## 1. Look at the state

```bash
cd "$(git rev-parse --show-toplevel)"
git status --short --branch
git fetch origin
git rev-list --left-right --count '@{u}...HEAD'   # behind, ahead
git diff --stat HEAD
```

- Behind only: run `git merge --ff-only '@{u}'`. If git refuses, stop and explain.
- Behind and ahead: stop, show both sets of commits, and ask how to combine them.
- Nothing changed and nothing ahead: say so and finish. Nothing changed but ahead: go to step 5.
- A merge or rebase in progress, or a detached HEAD: stop and explain.

## 2. Keep local files out

Make sure `.gitignore` has these lines. Add only the missing ones and include the file in the commit:

```
.venv/
__pycache__/
work/
data_objects.xlsx
data_objects.json
.env
.claude/settings.local.json
```

If `OUTPUT_FILE` or `WORKING_FOLDER` in `object_analyzer.py` has another value, ignore that too, with the `.json` copy of the output. `sample_output.*` holds invented data and is meant to be committed.

## 3. Test

If a `.py` file changed, run `.venv/bin/python test_object_analyzer.py` (or `python3` if there is no `.venv`).

- Tests fail: stop, show which failed, and ask before committing.
- Tests can't start because a package is missing: continue, and say in the report that they weren't run.

## 4. Stage and commit

Read the diff, but never print the value of `BITBUCKET_TOKEN` in chat, output or the commit message. To view the diff of `object_analyzer.py`, mask it:

```bash
git diff HEAD -- object_analyzer.py | sed -E 's/^([-+ ]?BITBUCKET_TOKEN *= *).*/\1***/'
```

Stage, then swap the staged copy's Bitbucket token and URL for the placeholders. The user's file on disk keeps its real settings:

```bash
git add -A
git show :object_analyzer.py \
  | sed -E -e "s#^(BITBUCKET_TOKEN *= *)(\"[^\"]*\"|'[^']*')#\1\"PUT-YOUR-TOKEN-HERE\"#" \
           -e "s#^(BITBUCKET_URL *= *)(\"[^\"]*\"|'[^']*')#\1\"https://bitbucket.example.com\"#" \
  > "$(git rev-parse --git-dir)/clean_analyzer.py"
blob=$(git hash-object -w "$(git rev-parse --git-dir)/clean_analyzer.py")
mode=$(git ls-files -s object_analyzer.py | cut -d' ' -f1)
git update-index --cacheinfo "$mode,$blob,object_analyzer.py"
rm "$(git rev-parse --git-dir)/clean_analyzer.py"
git diff --cached --name-status
```

Check the list of staged files. Unstage (`git restore --staged <file>`) and mention anything that looks like a secret, a scan result or an unrelated large file. If nothing is left to commit, don't make an empty commit.

Commit with one short line saying what changed, based on the diff, such as `List every class in model folders`. Use the user's wording if they gave a message.

```bash
git commit -m "<message>"
```

## 5. Check for the token, then push

This checks every commit about to be pushed, and prints no secret:

```bash
token=$(sed -nE "s/^BITBUCKET_TOKEN *= *[\"']([^\"']*)[\"'].*/\1/p" object_analyzer.py)
if [ -z "$token" ]; then echo "STOP: could not read BITBUCKET_TOKEN"
elif [ "$token" = "PUT-YOUR-TOKEN-HERE" ]; then echo "OK: no token set"
elif git log -p '@{u}..HEAD' | grep -qF -e "$token"; then echo "STOP: token is in a commit"
else echo "OK: token not in commits"; fi
```

Only on `OK`:

```bash
git push origin HEAD
```

- `STOP`: don't push. Explain which case it is and ask. Removing a token from an unpushed commit rewrites that commit, so get a yes first.
- Token already on GitHub: tell the user to revoke it in Bitbucket, because deleting it from the code doesn't make it safe.
- Rejected because the remote moved: go back to step 1.
- `Permission denied (publickey)` or a passphrase prompt: the commit is safe locally. Ask the user to unlock or add their SSH key, then push again.

Never use `--force` or `--no-verify`, and never change the remote URL or git identity.

## 6. Report

Confirm with `git status --short --branch`, then give the commit message, short hash, files included, test result, and whether the push succeeded. If the user has a real token or URL set, `object_analyzer.py` will still show as modified. That is expected: it is their local settings, which were left out on purpose.
