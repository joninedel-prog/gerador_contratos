sudo apt update
sudo apt install -y php-fpm php-sqlite3 sqlite3
php -v
sudo mkdir -p /var/www/dados
sudo chown www-data:www-data /var/www/dados
sudo chmod 770 /var/www/dados
ls /run/php/
