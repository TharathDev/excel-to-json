#!/usr/bin/env bash
set -euo pipefail

PROJECT_DIR="/Users/xiaowei/Documents/AIBODIA/services/excel2json"
CERT_DIR="$PROJECT_DIR/local-certs"
APACHE_CONF_SRC="$PROJECT_DIR/json-dev.httpd.conf"
APACHE_CONF_DEST="/etc/apache2/other/json-dev.conf"
APACHE_CERT_DIR="/private/etc/apache2/certs"
APACHE_CERT_CRT="$APACHE_CERT_DIR/json.dev.crt"
APACHE_CERT_KEY="$APACHE_CERT_DIR/json.dev.key"
WEBROOT="/Library/WebServer/Documents/json.dev"
SERVERNAME_CONF="/etc/apache2/other/servername.conf"
CA_CERT="$CERT_DIR/local-dev-ca.crt"

if ! command -v openssl >/dev/null 2>&1; then
  echo "openssl is required."
  exit 1
fi

mkdir -p "$CERT_DIR"

if [[ ! -f "$CERT_DIR/local-dev-ca.key" || ! -f "$CERT_DIR/local-dev-ca.crt" ]]; then
  openssl genrsa -out "$CERT_DIR/local-dev-ca.key" 2048 >/dev/null 2>&1
  openssl req -x509 -new -nodes -key "$CERT_DIR/local-dev-ca.key" -sha256 -days 3650 \
    -out "$CERT_DIR/local-dev-ca.crt" -subj "/CN=Local Dev CA" >/dev/null 2>&1
fi

if [[ ! -f "$CERT_DIR/json.dev.key" || ! -f "$CERT_DIR/json.dev.crt" ]]; then
  openssl genrsa -out "$CERT_DIR/json.dev.key" 2048 >/dev/null 2>&1
  cat > "$CERT_DIR/json.dev.ext" <<'EOT'
subjectAltName=DNS:json.dev
extendedKeyUsage=serverAuth
EOT
  openssl req -new -key "$CERT_DIR/json.dev.key" -out "$CERT_DIR/json.dev.csr" \
    -subj "/CN=json.dev" >/dev/null 2>&1
  openssl x509 -req -in "$CERT_DIR/json.dev.csr" -CA "$CERT_DIR/local-dev-ca.crt" \
    -CAkey "$CERT_DIR/local-dev-ca.key" -CAcreateserial -out "$CERT_DIR/json.dev.crt" \
    -days 825 -sha256 -extfile "$CERT_DIR/json.dev.ext" >/dev/null 2>&1
fi

cat > "$APACHE_CONF_SRC" <<EOT
# Local domain for Excel to JSON app
<IfModule !socache_shmcb_module>
LoadModule socache_shmcb_module libexec/apache2/mod_socache_shmcb.so
</IfModule>
<IfModule !ssl_module>
LoadModule ssl_module libexec/apache2/mod_ssl.so
</IfModule>

Listen 443

<VirtualHost *:80>
    ServerName json.dev
    Redirect permanent / https://json.dev/
</VirtualHost>

<VirtualHost *:443>
    ServerName json.dev
    DocumentRoot "$WEBROOT"

    SSLEngine on
    SSLCertificateFile "$APACHE_CERT_CRT"
    SSLCertificateKeyFile "$APACHE_CERT_KEY"

    <Directory "$WEBROOT">
        Options Indexes FollowSymLinks
        AllowOverride None
        Require all granted
    </Directory>

    ErrorLog "/private/var/log/apache2/json.dev-error.log"
    CustomLog "/private/var/log/apache2/json.dev-access.log" common
</VirtualHost>
EOT

echo "This step needs your macOS password (sudo)"
sudo cp "$APACHE_CONF_SRC" "$APACHE_CONF_DEST"

sudo mkdir -p "$APACHE_CERT_DIR"
sudo cp "$CERT_DIR/json.dev.crt" "$APACHE_CERT_CRT"
sudo cp "$CERT_DIR/json.dev.key" "$APACHE_CERT_KEY"
sudo chmod 644 "$APACHE_CERT_CRT"
sudo chmod 600 "$APACHE_CERT_KEY"

sudo mkdir -p "$WEBROOT"
sudo rsync -a --delete \
  --exclude "local-certs" \
  --exclude "scripts" \
  --exclude ".git" \
  "$PROJECT_DIR"/ "$WEBROOT"/

echo "ServerName localhost" | sudo tee "$SERVERNAME_CONF" >/dev/null

if ! grep -qE '^\s*127\.0\.0\.1\s+json\.dev(\s|$)' /etc/hosts; then
  echo '127.0.0.1 json.dev' | sudo tee -a /etc/hosts >/dev/null
fi

if ! sudo security find-certificate -c "Local Dev CA" /Library/Keychains/System.keychain >/dev/null 2>&1; then
  sudo security add-trusted-cert -d -r trustRoot -k /Library/Keychains/System.keychain "$CA_CERT"
fi

sudo apachectl -t
if ! sudo apachectl -k restart; then
  sudo apachectl -k start
fi

echo "Done. Open: https://json.dev"
