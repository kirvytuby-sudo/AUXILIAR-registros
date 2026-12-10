"""
_device_push.py  — Autentica con GitHub via Device Flow y hace git push.
Ejecutar desde: cmd /c python _device_push.py
"""
import urllib.request, urllib.parse, json, time, subprocess, sys, os

REPO   = r"C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA"
CLIENT = "0120e057bd645470c1ed"   # Git Credential Manager client_id
SCOPE  = "repo"
OUT    = os.path.join(REPO, "_device_result.json")

def gh_post(url, data):
    body = urllib.parse.urlencode(data).encode()
    req  = urllib.request.Request(url, data=body,
           headers={"Accept": "application/json",
                    "Content-Type": "application/x-www-form-urlencoded"})
    with urllib.request.urlopen(req, timeout=15) as r:
        return json.loads(r.read())

print("=== GitHub Device Flow Push ===\n")

# Step 1: Request device + user codes
print("Solicitando código de dispositivo...")
d = gh_post("https://github.com/login/device/code",
            {"client_id": CLIENT, "scope": SCOPE})

device_code = d["device_code"]
user_code   = d["user_code"]
verify_uri  = d.get("verification_uri", "https://github.com/activate")
interval    = int(d.get("interval", 5))
expires     = int(d.get("expires_in", 900))

# Save result for Claude to read
with open(OUT, "w") as f:
    json.dump({"user_code": user_code, "verify_uri": verify_uri,
               "status": "waiting"}, f, indent=2)

print(f"\n{'='*50}")
print(f"  Ve a:  {verify_uri}")
print(f"  Escribe el código:  {user_code}")
print(f"{'='*50}\n")
print("Esperando autorización...", flush=True)

# Step 2: Poll for token
token = None
deadline = time.time() + expires
while time.time() < deadline:
    time.sleep(interval)
    try:
        t = gh_post("https://github.com/login/oauth/access_token",
                    {"client_id": CLIENT, "device_code": device_code,
                     "grant_type": "urn:ietf:params:oauth:grant-type:device_code"})
        if "access_token" in t:
            token = t["access_token"]
            break
        err = t.get("error", "")
        if err == "authorization_pending":
            print("  Pendiente...", flush=True)
        elif err == "slow_down":
            interval += 5
        elif err in ("expired_token", "access_denied"):
            print(f"Error: {err}")
            sys.exit(1)
    except Exception as e:
        print(f"  Error polling: {e}")

if not token:
    print("Tiempo de espera agotado.")
    with open(OUT, "w") as f:
        json.dump({"status": "timeout"}, f)
    sys.exit(1)

print(f"\nToken recibido!")
with open(OUT, "w") as f:
    json.dump({"status": "authorized"}, f)

# Step 3: git push using token in URL
push_url = f"https://kirvytuby-sudo:{token}@github.com/kirvytuby-sudo/AUXILIAR-registros.git"
print("\nHaciendo git push...")

# Ensure remote uses token URL
subprocess.run(["git", "remote", "remove", "origin"],
               cwd=REPO, capture_output=True)
subprocess.run(["git", "remote", "add", "origin", push_url],
               cwd=REPO, capture_output=True)

r = subprocess.run(
    ["git", "push", "-u", "origin", "main"],
    cwd=REPO, capture_output=True, text=True,
    env={**os.environ, "GIT_TERMINAL_PROMPT": "0"})

print(r.stdout)
print(r.stderr)

if r.returncode == 0:
    print("\n✅ ¡Push exitoso!")
    with open(OUT, "w") as f:
        json.dump({"status": "pushed"}, f)
else:
    print(f"\n❌ Push falló (código {r.returncode})")

# Reset remote to clean HTTPS (no token in URL)
subprocess.run(["git", "remote", "set-url", "origin",
                "https://github.com/kirvytuby-sudo/AUXILIAR-registros.git"],
               cwd=REPO, capture_output=True)

input("\n=== Presiona Enter para cerrar ===")
