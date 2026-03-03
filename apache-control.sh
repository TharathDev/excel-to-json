#!/bin/bash

# Required parameters:
# @raycast.schemaVersion 1
# @raycast.title Apache Control
# @raycast.mode silent
# @raycast.packageName Web Tools

# @raycast.argument1 { "type": "text", "placeholder": "start/stop/restart" }

sudo /usr/sbin/apachectl -k "$1"
echo "Apache $1ed successfully"