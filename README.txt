MILL SHIFT LOG - INSTALL (PC + iPhone 14). Needs Python 3 only (no admin rights, nothing to install).

1. Copy your current Mill Shift Log HTML file into this folder and name it  source.html
   (it must already contain Patches 1-4).
2. Double-click Start_Server.bat and keep the window open. Allow Windows Firewall on Private networks
   if asked (choose Cancel if you only need the PC; the phone needs it allowed).
   Optional: Install_Autostart.bat starts the server hidden when Windows starts.

PC APP
 Open http://localhost:8080 in Chrome or Edge, click the install icon in the address bar
 (Edge: ... > Apps > Install this site as an app). It gets its own window and desktop icon.

IPHONE 14
 Phone and PC on the same Wi-Fi. In the PC app: sidebar > Connect phone (QR).
 Scan with the Camera, open in Safari, Share > Add to Home Screen.
 Open Shift Log from the Home Screen. It syncs automatically; More > Sync now forces it.

OFFLINE ON IPHONE / SYNC AWAY FROM THE PLANT WI-FI
 iOS only keeps an app available offline over https. Use Tailscale on the PC and iPhone and put the
 server behind it (tailscale serve --bg 8080), then use the https address it prints.

Data lives in data.json (daily copies in /backups). Back it up like any important file.

IPHONE APP FOR OFFLINE USE (no PC needed to open it)
 Start_Server.bat also creates a folder called  iphone_app . Upload that whole folder to any free
 https static host (for example Netlify Drop, GitHub Pages or Cloudflare Pages). On the iPhone open the
 https address in Safari > Share > Add to Home Screen. It then opens and works with no signal.
 The page holds no data; records stay on the phone. Move data between phone and PC with
 More > Backup / Restore (a .json file you can AirDrop, WhatsApp or save to Files), or use Tailscale
 https sync as described above.
