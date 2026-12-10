KESARI FOOD PRODUCT - MACHINE-WISE UTILITY MAINTENANCE DASHBOARD

WINDOWS PAR CHALANE KA TARIKA:
1. Is ZIP file ko Extract All karein.
2. Computer mein Python 3 install hona chahiye:
   https://www.python.org/downloads/
   Install karte waqt "Add Python to PATH" zaroor select karein.
3. Agar aapke purane folder mein purani maintenance.db file hai to pehle uska backup lein ya delete karein taaki naya machine-wise import (GENERATOR 1/2, RO 1/2, COMPRESSOR 1/2, UPS 1/2, VCB 1/2) clean ban sake.
4. Extract kiye folder mein run_windows.bat par double-click karein.
5. Browser mein http://127.0.0.1:5050 kholein.

ADMIN LOGIN:
- .env mein har setting alag line par KEY=value format mein rakhein; PowerShell wala $env: syntax .env mein na likhein.
- App start hone par .env automatically load hoti hai. Requirements dobara install karein: python -m pip install -r requirements.txt
- Agar .env ki jagah PowerShell environment use kar rahe hain, ye commands terminal mein chalayein (inhein .env mein paste na karein):
  $env:ADMIN_USERNAME="admin"
  $env:ADMIN_PASSWORD="apna-12-characters-se-lamba-password"
  $env:FLASK_SECRET_KEY="ek-lamba-random-secret"
  python app.py
- Pehli baar start hone par admin account banega; password database mein hash karke save hota hai. Baad ke starts par environment password existing account ko reset nahi karta.
- Sabhi dashboard aur report pages login ke peeche hain. Public signup nahi hai.

LIGHTSAIL UBUNTU VPS (VPN-ONLY DEPLOYMENT):
- Windows wali .env file server par copy na karein. Project ko /opt/kesari-maintenance-dashboard mein copy karein; service account aur venv banane ke commands:
  sudo apt update && sudo apt install -y python3-venv
  sudo useradd --system --home-dir /opt/kesari-maintenance-dashboard --shell /usr/sbin/nologin kesari-dashboard
  sudo chown -R kesari-dashboard:kesari-dashboard /opt/kesari-maintenance-dashboard
  sudo -u kesari-dashboard python3 -m venv /opt/kesari-maintenance-dashboard/.venv
  sudo -u kesari-dashboard /opt/kesari-maintenance-dashboard/.venv/bin/pip install -r /opt/kesari-maintenance-dashboard/requirements.txt
- Server par nayi .env banayein (KEY=value format), ADMIN_USERNAME, ADMIN_PASSWORD (kam se kam 12 characters), aur FLASK_SECRET_KEY set karein. Phir sudo chown kesari-dashboard:kesari-dashboard /opt/kesari-maintenance-dashboard/.env aur sudo chmod 600 /opt/kesari-maintenance-dashboard/.env chalayein.
- VPN interface ka IP ip -brief addr se dekhein. kesari-maintenance-dashboard.service mein example 10.8.0.1 ko apne VPN interface IP se replace karein. Phir:
  sudo cp /opt/kesari-maintenance-dashboard/kesari-maintenance-dashboard.service /etc/systemd/system/
  sudo systemctl daemon-reload
  sudo systemctl enable --now kesari-maintenance-dashboard
- VPN interface par TCP 5050 ko allow karein (jaise sudo ufw allow in on wg0 to any port 5050 proto tcp; apne interface ke naam se wg0 badlein). Lightsail firewall mein TCP 5050 ko public internet ke liye open na karein. Lightsail firewall mein VPN ka apna connection port hi allow karein.
- VPN connected client par http://<VPN-IP>:5050 kholein. Dashboard traffic VPN tunnel ke andar rahega.
- Database ko app directory mein likhne ke liye service user ko us directory ka ownership dein. Logs: journalctl -u kesari-maintenance-dashboard -f

NAYE FEATURES:
- Dashboard par sabhi machines (GENERATOR 1, GENERATOR 2, RO 1, RO 2, COMPRESSOR 1, COMPRESSOR 2, UPS 1, UPS 2, VCB 1, VCB 2, BOILER, TRANSFORMER, SERVO, GEARBOX) alag-alag cards aur subtotal ke saath dikhengi.
- Upar machine filter pills se kisi bhi ek machine ka data turant filter kar sakte hain.
- Excel Export (/export.xlsx) mein 2 sheets milengi: MACHINE_SUMMARY aur MACHINE_WISE_DATA (formulas aur status highlight ke saath).
- PDF Report (/report.pdf) aur Email Report bhi machine-wise grouping ke saath update kar di gayi hai.
