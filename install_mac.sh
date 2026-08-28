#!/bin/bash
WEF_DIR="$HOME/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef"
mkdir -p "$WEF_DIR"
rm -f "$WEF_DIR/manifest.xml"

cp -f "$(pwd)/manifest.xml" "$WEF_DIR/kimi-in-powerpoint.manifest.xml"
echo "已成功将 manifest.xml 复制到: $WEF_DIR/kimi-in-powerpoint.manifest.xml"
ls -la "$WEF_DIR"
