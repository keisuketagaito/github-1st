#!/bin/bash
# usage: lorecalc.sh in.xlsx outdir   (LibreOffice で全数式を強制再計算して書き出す)
P=/tmp/lo-recalc-profile
mkdir -p $P/user
cat > $P/user/registrymodifications.xcu <<'X'
<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="ODFRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>
X
mkdir -p "$2"
timeout 300 soffice --headless --norestore -env:UserInstallation=file://$P --convert-to xlsx --outdir "$2" "$1" 2>&1 | tail -1
