# tips

Assume that the structure of the directories is as follows;

```
proj(this repo)
├── books(prepare separately)
│   ├── ex001.xlsm
│   ├── ex002.xlsm
├── scripts
├── src(other repo)
│   ├── ex001/Module1.bas
│   ├── ex002/Module1.bas
├── templates
└── vbac
```

[knknkn1162/vba100_knock](https://github.com/knknkn1162/vba100_knock) repository is the example of `src`.

# single xlsm file

You can automate excel macro by `make <action> XLSM=<xlsm basename>`;

## edit in editor and run macro

```sh
# 1. edit vba code as you like
# 2. import and run
make import run XLSM=ex001
# 3. use VBEditor as debugger (and goto #2)
```

## start vba code editing from template

```sh
# 1. edit ./template/template.bas
# 2. copy this template code
make template XLSM=ex001
```

## remove macros in the vba project in xlsm

```sh
# 1. remove macros
make unbind XLSM=ex001
```

## force-quit Excel Application

```sh
# 1. run macro as always
make run XLSM=ex001
# 2. If you quit excel vba, push Ctrl-C to terminate forcibly:)
```

## run different `Sub` procedure

+ Default entrypoint is `Sub main()`, but you can change it by `ENTRYPOINT`

```sh
make run XLSM=ex001 ENTRYPOINT=test
```

## capture worksheet as image before and after run macro

```sh
# export as pdf and convert pdf -> png.
make run XLSM=ex001 CAP_DIR=img
```

## git commit/push modified/created code

```sh
# modify or create your vba code(commit msg is "implement macro in ex001.xlsm")
make push XLSM=ex001
# or you can change commit message
make push XLSM=ex001 COMMIT_MSG="modify"
```

## record macro and export it

```sh
# 1. record macro (in excel Application)
# 2. save xlsm file
# 3. export it
make export XLSM=ex001
# 4. use editor as you like!
```

# handle multiple xlsm files

## import/export all xlsms in directory

```sh
make import-all
# or you can export macros in src/*.xlsm
make export-all
```

## remove all macros in each xlsm project in directory

```sh
make unbind-all
```