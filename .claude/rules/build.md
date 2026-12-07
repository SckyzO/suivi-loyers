---
paths:
  - "packaging/**"
  - "Dockerfile.linux"
  - "build-flet.bat"
  - ".github/workflows/**"
  - "tests/verrou_windows.py"
---
# Build et CI

Suite de la puce « Mainteneur » de `CLAUDE.md` (build Linux dans Docker, `.exe` côté Windows).

Runtime hook `packaging/pyi_rth_linux.py` : (1) fige `FLET_LINUX_DISTRO` à
  la distro du build (sinon flet-desktop cherche l'archive client sous le nom de la distro de
  l'**hôte** et tente un téléchargement GitHub) ; (2) rend aux sous-processus le
  `LD_LIBRARY_PATH` d'origine (sinon le client Flutter hérite des libs PyInstaller, Mesa de
  l'hôte échoue : « No provider of eglGetPlatformDisplayEXT », le client meurt). CI :
  `build.yml` (jobs `windows` + `linux` avec test de lancement sous Xvfb, puis `release`
  unique sur tag `v*`) ; `ci.yml` lance lint + tests sous Linux **et** sous Windows (job
  `windows` : smoke, tests de l'interface, et `tests/verrou_windows.py` qui reproduit le
  verrou d'un classeur ouvert dans Excel avec `CreateFileW`).
