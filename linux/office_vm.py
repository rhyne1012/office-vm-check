"""Talk to the Windows VM from Linux: virsh for power and address, qemu-guest-agent for setup.

Standard library only. Used by `office-check` (the client) and `install-to-vm` (the setup).

Settings come from ~/.config/office-vm-check/config.ini (see config.example.ini); an environment
variable of the same meaning wins over the file.
"""
import base64
import configparser
import json
import os
import subprocess
import time
import urllib.request
from pathlib import Path

CONFIG_DIR = Path(os.environ.get('XDG_CONFIG_HOME') or Path.home() / '.config') / 'office-vm-check'
CONFIG_FILE = CONFIG_DIR / 'config.ini'
TOKEN_FILE = CONFIG_DIR / 'token'
PORT = 8766  # the server's port in the VM (fixed: the VM side is set up for this one)

_cfg = configparser.ConfigParser()
_cfg.read(CONFIG_FILE, encoding='utf-8')


def setting(env, section, key, default=None):
    return os.environ.get(env) or _cfg.get(section, key, fallback='').strip() or default


VM = setting('OFFICE_CHECK_VM', 'vm', 'name')
CONN = setting('OFFICE_CHECK_CONNECT', 'vm', 'connect', 'qemu:///system')
FIXED_IP = setting('OFFICE_CHECK_IP', 'vm', 'ip')
# Windows programs that mean someone is working in the VM (office-check then leaves it on).
BUSY_PROGRAMS = [p.strip() for p in setting('OFFICE_CHECK_BUSY_PROGRAMS', 'vm', 'busy_programs', '').split(',')
                 if p.strip()]
OUT_DIR = Path(setting('OFFICE_CHECK_OUT', 'output', 'dir', '~/office-check-results')).expanduser()


def save_settings(**values):
    """Write settings into config.ini, keeping the others. values: section__key=value."""
    cp = configparser.ConfigParser()
    cp.read(CONFIG_FILE, encoding='utf-8')
    for k, v in values.items():
        section, key = k.split('__')
        if not cp.has_section(section):
            cp.add_section(section)
        cp.set(section, key, str(v))
    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
        cp.write(f)


def virsh(*args, check=True):
    if not VM:
        raise RuntimeError(f'which VM? set [vm] name in {CONFIG_FILE} '
                           f'(or run install-to-vm --vm NAME; `virsh list --all` shows the names)')
    # LC_ALL=C: the state names and tables are parsed, and virsh translates them on localized systems
    p = subprocess.run(['virsh', '-c', CONN, *args], capture_output=True, text=True,
                       env={**os.environ, 'LC_ALL': 'C'})
    if check and p.returncode != 0:
        raise RuntimeError(f'virsh {" ".join(args)} failed: {p.stderr.strip() or p.stdout.strip()}')
    return p.stdout


def state():
    return virsh('domstate', VM).strip()


_ip_cache = None


def ip():
    """The VM's IPv4 address: [vm] ip if set, else libvirt's DHCP lease, else the guest agent."""
    global _ip_cache
    if FIXED_IP:
        return FIXED_IP
    if _ip_cache:
        return _ip_cache
    for source in ('lease', 'agent'):
        out = virsh('domifaddr', VM, '--source', source, check=False)
        for line in out.splitlines():
            parts = line.split()
            if len(parts) >= 4 and parts[-2] == 'ipv4':
                addr = parts[-1].split('/')[0]
                if not addr.startswith(('127.', '169.254.')):
                    _ip_cache = addr
                    return addr
    raise RuntimeError(f'cannot find the address of VM {VM}; set [vm] ip in {CONFIG_FILE}')


def health(timeout=3):
    with urllib.request.urlopen(f'http://{ip()}:{PORT}/health', timeout=timeout) as r:
        return json.loads(r.read().decode('utf-8'))


def domid():
    return virsh('domid', VM, check=False).strip()


def start_and_wait(wait_s=240, need_server=True, say=print):
    """Bring the VM to running from whatever state it is in. Returns True if this call booted it.

    running: used as it is. shut off / crashed: booted. in shutdown: wait until off, then boot.
    paused: resumed (someone paused it, so it is not ours to shut down). pmsuspended: woken.
    """
    # The state can change while we wait: someone may be shutting the VM down right now (a
    # Windows shutdown can still show as "running" until it is off). So look again every round.
    started = False
    said = set()
    t0 = time.time()
    while time.time() - t0 < wait_s:
        st = state()
        if st in ('shut off', 'crashed'):
            say(f'starting VM {VM} ...')
            virsh('start', VM)
            started = True
            t0 = time.time()  # the boot gets the whole wait
        elif st == 'in shutdown':
            if 'down' not in said:
                say(f'VM {VM} is shutting down; it will be started again when it is off ...')
                said.add('down')
        elif st == 'paused':
            say(f'VM {VM} was paused; resuming it')
            virsh('resume', VM)
        elif st == 'pmsuspended':
            say(f'VM {VM} was asleep; waking it')
            virsh('dompmwakeup', VM)
        elif st == 'running':
            try:
                if need_server:
                    health()
                else:
                    qga({'execute': 'guest-ping'})
                return started
            except Exception:
                pass
        else:
            raise RuntimeError(f'VM {VM} is "{st}"; not touching it')
        time.sleep(2)
    raise RuntimeError(f'VM {VM} did not become ready within {wait_s} s '
                       f'({"office-check server" if need_server else "guest agent"} not answering)')


def shutdown_and_wait(wait_s=120, say=print):
    if state() != 'running':
        return
    say(f'shutting VM {VM} down ...')
    virsh('shutdown', VM)
    t0 = time.time()
    while time.time() - t0 < wait_s:
        if state() == 'shut off':
            return
        time.sleep(2)
    say(f'warning: VM {VM} still running after {wait_s} s')


# ---------------------------------------------------------------- is someone else using the VM?

def viewer_connected():
    """True if a SPICE/VNC viewer (virt-manager console, virt-viewer) is showing the VM's screen.

    Asks QEMU itself: a local virt-manager gets the display over a socket pair, not over TCP,
    so counting connections on the display port would miss it.
    """
    asked = False
    for command, clients in (('query-spice', 'channels'), ('query-vnc', 'clients')):
        try:
            r = json.loads(virsh('qemu-monitor-command', VM, json.dumps({'execute': command})))['return']
        except Exception:
            continue  # e.g. this VM has no SPICE
        asked = True
        if r.get('enabled') and r.get(clients):
            return True
    return not asked  # cannot tell: assume someone is watching


def busy_program_running():
    """The first of [vm] busy_programs running in the VM, or None.

    Meant for programs that are not started at boot, only when someone works in the VM.
    """
    if not BUSY_PROGRAMS:
        return None
    names = ','.join("'" + n.replace("'", "''") + "'" for n in BUSY_PROGRAMS)
    try:
        # Get-Process finding nothing is an error in PowerShell's eyes; exit 0 says the question worked.
        code, out, _ = ps(f"$p = Get-Process -Name {names} -ErrorAction SilentlyContinue | "
                          f"Select-Object -First 1 -ExpandProperty ProcessName; if ($p) {{ $p }}; exit 0",
                          wait_s=60)
        if code != 0:
            return 'unknown (could not ask the VM)'
        return out.strip() or None
    except Exception:
        return 'unknown (could not ask the VM)'  # cannot tell: assume it is in use


# ---------------------------------------------------------------- qemu-guest-agent

def qga(cmd, timeout=None):
    out = virsh('qemu-agent-command', VM, json.dumps(cmd),
                *(['--timeout', str(timeout)] if timeout else []))
    return json.loads(out).get('return')


def ps(script, wait_s=600):
    """Run a PowerShell script in the VM as SYSTEM. Returns (exit code, stdout, stderr)."""
    enc = base64.b64encode(("$ProgressPreference='SilentlyContinue'\n" + script)
                           .encode('utf-16-le')).decode()
    pid = qga({'execute': 'guest-exec', 'arguments': {
        'path': 'powershell.exe',
        'arg': ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-EncodedCommand', enc],
        'capture-output': True}})['pid']
    t0 = time.time()
    while time.time() - t0 < wait_s:
        st = qga({'execute': 'guest-exec-status', 'arguments': {'pid': pid}})
        if st.get('exited'):
            dec = lambda k: base64.b64decode(st.get(k, '')).decode('utf-8', 'replace')
            err = '\n'.join(l for l in dec('err-data').splitlines()
                            if not l.startswith(('#< CLIXML', '<Objs')))
            return st.get('exitcode'), dec('out-data'), err
        time.sleep(1)
    raise RuntimeError(f'PowerShell in VM did not finish in {wait_s} s')


def write_file(win_path, data, chunk=1 << 20):
    """Write bytes to a file in the VM (overwrites)."""
    h = qga({'execute': 'guest-file-open', 'arguments': {'path': win_path, 'mode': 'wb'}})
    try:
        for i in range(0, len(data), chunk):
            qga({'execute': 'guest-file-write', 'arguments': {
                'handle': h, 'buf-b64': base64.b64encode(data[i:i + chunk]).decode()}})
    finally:
        qga({'execute': 'guest-file-close', 'arguments': {'handle': h}})
