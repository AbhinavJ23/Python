# =========================================================================
# 📍 FILE: trialcheck.py -> User + Hardware + Online UTC Validation
# =========================================================================
import os
import winreg
import hashlib
import urllib.request
from email.utils import parsedate_to_datetime
from datetime import datetime, timezone
import users  # Imports AUTHORIZED_USERS from users.py


def get_windows_machine_id() -> str:
    """
    Generates a tamper-resistant 16-character hardware fingerprint from
    Windows Registry MachineGuid + ProcessorNameString.
    """
    raw_components = []
    try:
        key = winreg.OpenKey(
            winreg.HKEY_LOCAL_MACHINE,
            r"SOFTWARE\Microsoft\Cryptography",
            0,
            winreg.KEY_READ | winreg.KEY_WOW64_64KEY
        )
        machine_guid, _ = winreg.QueryValueEx(key, "MachineGuid")
        winreg.CloseKey(key)
        raw_components.append(str(machine_guid))
    except Exception:
        pass

    try:
        cpu_key = winreg.OpenKey(
            winreg.HKEY_LOCAL_MACHINE,
            r"HARDWARE\DESCRIPTION\System\CentralProcessor\0",
            0,
            winreg.KEY_READ
        )
        cpu_id, _ = winreg.QueryValueEx(cpu_key, "ProcessorNameString")
        winreg.CloseKey(cpu_key)
        raw_components.append(str(cpu_id).strip())
    except Exception:
        pass

    fingerprint_seed = "|".join(raw_components) if raw_components else "FALLBACK-ID"
    return hashlib.sha256(fingerprint_seed.encode("utf-8")).hexdigest()[:16].upper()


def get_computer_name() -> str:
    """Returns the current Windows PC hostname."""
    return os.environ.get("COMPUTERNAME", "UNKNOWN-PC").strip().upper()


def get_verified_utc_date():
    """
    Fetches true UTC date from HTTPS headers to prevent clock rollback tampering.
    """
    endpoints = ["https://kite.trade", "https://google.com"]
    for url in endpoints:
        try:
            req = urllib.request.Request(url, method="HEAD")
            with urllib.request.urlopen(req, timeout=4) as resp:
                date_header = resp.headers.get("Date")
                if date_header:
                    server_dt = parsedate_to_datetime(date_header)
                    return server_dt.astimezone(timezone.utc).date(), None
        except Exception:
            continue

    return None, "Unable to verify network time. Please ensure an active internet connection."


def validate_user_license(user_id_input: str) -> tuple[bool, str]:
    """
    Validates a User ID against users.py, checking:
    1. User existence & active flag
    2. Hardware Machine ID lock
    3. Online UTC clock integrity & user-specific expiration date
    Returns: (is_valid: bool, message: str)
    """
    clean_uid = user_id_input.strip().upper()
    current_machine_id = get_windows_machine_id()
    current_pc_name = get_computer_name()

    # 1. Check if User ID is registered in users.py
    user_record = users.AUTHORIZED_USERS.get(clean_uid)
    if not user_record:
        return (
            False,
            f"User ID '{clean_uid}' is not registered. "
            f"Share your Device ID ({current_machine_id}) and PC Name ({current_pc_name}) with support to register."
        )

    # 2. Check if Account is Active
    if not user_record.get("active", False):
        return False, f"Account '{clean_uid}' is currently inactive or suspended. Please contact support."

    # 3. Hardware Machine ID Verification (if machine_id is specified in users.py)
    registered_machine_id = user_record.get("machine_id", "").strip().upper()
    if registered_machine_id and current_machine_id != registered_machine_id:
        return (
            False,
            f"Device Mismatch for '{clean_uid}'. This license is locked to another computer. "
            f"(Current Device ID: {current_machine_id} | PC: {current_pc_name})"
        )

    # 4. Anti-Clock-Tampering & Per-User Expiration Check
    verified_date, net_err = get_verified_utc_date()
    if verified_date is None:
        return False, net_err

    local_utc_date = datetime.now(timezone.utc).date()
    if (verified_date - local_utc_date).days > 1:
        return (
            False,
            "System clock mismatch detected. Please enable automatic date/time sync in Windows."
        )

    expiry_str = user_record.get("expiry_date", "2000-01-01")
    expiry_date = datetime.strptime(expiry_str, "%Y-%m-%d").date()
    if verified_date > expiry_date:
        return (
            False,
            f"Subscription for '{clean_uid}' expired on {expiry_str}. Please contact support to renew."
        )

    days_left = (expiry_date - verified_date).days
    display_name = user_record.get("username", clean_uid)
    return True, f"Welcome {display_name} | License Active ({days_left} days left)"

def get_days_left_for_user(user_id_input: str):
    """
    Returns the number of days left until the user's license expires.
    If the user is not found or has no expiry date, returns -1.
    """
    clean_uid = user_id_input.strip().upper()
    user_record = users.AUTHORIZED_USERS.get(clean_uid)
    if not user_record:
        return None  # User not found

    expiry_str = user_record.get("expiry_date", None)
    if not expiry_str:
        return None  # No expiry date set

    try:
        expiry_date = datetime.strptime(expiry_str, "%Y-%m-%d").date()
        verified_date, _ = get_verified_utc_date()
        if verified_date is None:
            return None  # Unable to verify network time
        return (expiry_date - verified_date).days
    except ValueError:
        return None  # Invalid date format