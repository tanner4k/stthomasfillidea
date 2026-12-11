# stthomasfillidea

Auto-fills St. Thomas IDEA course evaluations in Chrome.

## macOS

1. In Chrome, enable **View → Developer → Allow JavaScript from Apple Events** (one-time).
2. Sign in to https://stthomas.campuslabs.com/eval-home/ in Chrome.
3. Run:

```zsh
mkdir -p ~/bin && curl -fsSL https://raw.githubusercontent.com/tanner4k/stthomasfillidea/main/stthomasfillidea -o ~/bin/stthomasfillidea && chmod +x ~/bin/stthomasfillidea && echo 'alias stthomasfillidea="$HOME/bin/stthomasfillidea"' >> ~/.zshrc && source ~/.zshrc
stthomasfillidea
```

## Windows

1. *(Optional, to use your already-signed-in Chrome)* Open `chrome://inspect/#remote-debugging` in Chrome and enable it. Otherwise it opens a Chrome window for you to sign in.
2. Run in PowerShell:

```powershell
irm https://raw.githubusercontent.com/tanner4k/stthomasfillidea/main/stthomasfillidea.ps1 -OutFile "$HOME\stthomasfillidea.ps1"
powershell -ExecutionPolicy Bypass -File "$HOME\stthomasfillidea.ps1"
```

Optional shortcut so you can just type `stthomasfillidea`:

```powershell
mkdir -Force (Split-Path $PROFILE) > $null; 'function stthomasfillidea { powershell -NoProfile -ExecutionPolicy Bypass -File "$HOME\stthomasfillidea.ps1" @args }' >> $PROFILE; . $PROFILE
```

## Flags

- macOS: `--all` (also refill submitted evals), `--no-comments`, `--dry-run`
- Windows: `-All`, `-NoComments`, `-DryRun`
