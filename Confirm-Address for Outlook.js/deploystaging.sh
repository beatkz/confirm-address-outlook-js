#! /bin/bash
TARGETDIR=/var/www/addin-staging/confirm-address-outlook-js/

git pull
npm run build:dev

rsync -av --delete dist/ $TARGETDIR