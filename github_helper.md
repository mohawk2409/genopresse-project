# Helper to use the github command

Step 1 and 2 have to be done in a terminal (it doesn't matter in which folder you are)

## 1. Install homebrew 🍺

You will need to install first Homebrew to be able to install git (Homebrew is a package manager/installer)

```bash
/bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"
```
## 2. Install git with Homebrew 

```bash
brew install git
```

if the command doesn't work try to close the terminal and re-run it.

# Part linked with the project

Copy the URL, launch a terminal in the project folder (genopresse-project...)

Run this command in the terminal :

```bash
git clone https://github.com/mohawk2409/genopresse-project.git
```

After, you will have to rerun this command :

```bash
pip install -r "requirements.txt"
```

# For each time a new version of the project is released 

Open a terminal in the project's folder (genopresse-project...) and run :

```bash
git pull 
```

This will take the newest version of each file in the project.
