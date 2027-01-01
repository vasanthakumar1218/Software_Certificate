"""Authentication and Role-Based Access Control (RBAC) for Accurate India Instruments API.

Uses Python standard library PBKDF2-HMAC-SHA256 for password hashing and
HMAC-SHA256 signed bearer tokens (zero external dependencies).
"""
from __future__ import annotations

import base64
import hashlib
import hmac
import json
import os
import secrets
import threading
import time
from collections import defaultdict
from typing import Callable, Dict, List, Literal, Optional, Tuple

from fastapi import Depends, HTTPException, status
from fastapi.security import HTTPAuthorizationCredentials, HTTPBearer
from pydantic import BaseModel, Field

from .config import DATA_DIR
from .database import get_conn, utc_now_iso

RoleType = Literal["admin", "engineer", "viewer"]

_SECRET_FILE = DATA_DIR / ".auth_secret"
_TOKEN_TTL_SECONDS = int(os.getenv("AUTH_TOKEN_TTL_SECONDS", str(12 * 3600)))
_PBKDF2_ITERATIONS = 200_000

_bearer_scheme = HTTPBearer(auto_error=False)

# In-memory login brute-force protection: max 5 failed attempts per (ip, username) in 5 minutes
_LOGIN_LOCK = threading.Lock()
_FAILED_LOGINS: Dict[Tuple[str, str], List[float]] = defaultdict(list)
_LOGIN_WINDOW_SECONDS = 300
_LOGIN_MAX_ATTEMPTS = 5


def check_login_rate_limit(client_ip: str, username: str) -> None:
    key = (client_ip or "unknown", (username or "").strip().lower())
    now = time.time()
    with _LOGIN_LOCK:
        recent = [t for t in _FAILED_LOGINS.get(key, []) if now - t < _LOGIN_WINDOW_SECONDS]
        _FAILED_LOGINS[key] = recent
        if len(recent) >= _LOGIN_MAX_ATTEMPTS:
            raise HTTPException(
                status_code=status.HTTP_429_TOO_MANY_REQUESTS,
                detail="Too many failed login attempts. Please wait 5 minutes and try again.",
            )


def record_login_result(client_ip: str, username: str, success: bool) -> None:
    key = (client_ip or "unknown", (username or "").strip().lower())
    now = time.time()
    with _LOGIN_LOCK:
        if success:
            _FAILED_LOGINS.pop(key, None)
        else:
            recent = [t for t in _FAILED_LOGINS.get(key, []) if now - t < _LOGIN_WINDOW_SECONDS]
            recent.append(now)
            _FAILED_LOGINS[key] = recent


def _get_auth_secret() -> bytes:
    env_secret = os.getenv("AUTH_SECRET")
    if env_secret:
        return env_secret.encode("utf-8")
    if _SECRET_FILE.exists():
        raw = _SECRET_FILE.read_text(encoding="utf-8").strip()
        if raw:
            return raw.encode("utf-8")
    generated = secrets.token_urlsafe(48)
    _SECRET_FILE.write_text(generated, encoding="utf-8")
    return generated.encode("utf-8")


def hash_password(password: str) -> str:
    salt = secrets.token_hex(16)
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), _PBKDF2_ITERATIONS)
    return f"pbkdf2_sha256${_PBKDF2_ITERATIONS}${salt}${dk.hex()}"


def verify_password(password: str, stored_hash: str) -> bool:
    try:
        algo, iter_str, salt, expected_hex = stored_hash.split("$", 3)
        if algo != "pbkdf2_sha256":
            return False
        dk = hashlib.pbkdf2_hmac(
            "sha256", password.encode("utf-8"), salt.encode("utf-8"), int(iter_str)
        )
        return hmac.compare_digest(dk.hex(), expected_hex)
    except Exception:
        return False


def _b64url_encode(data: bytes) -> str:
    return base64.urlsafe_b64encode(data).rstrip(b"=").decode("ascii")


def _b64url_decode(text: str) -> bytes:
    padding = "=" * (-len(text) % 4)
    return base64.urlsafe_b64decode(text + padding)


def create_access_token(user_id: int, username: str, role: str) -> str:
    now = int(time.time())
    header = _b64url_encode(json.dumps({"alg": "HS256", "typ": "JWT"}, separators=(",", ":")).encode("utf-8"))
    payload = _b64url_encode(
        json.dumps(
            {
                "sub": str(user_id),
                "username": username,
                "role": role,
                "iat": now,
                "exp": now + _TOKEN_TTL_SECONDS,
            },
            separators=(",", ":"),
        ).encode("utf-8")
    )
    signing_input = f"{header}.{payload}".encode("ascii")
    sig = hmac.new(_get_auth_secret(), signing_input, hashlib.sha256).digest()
    return f"{header}.{payload}.{_b64url_encode(sig)}"


def decode_access_token(token: str) -> Dict[str, object]:
    try:
        parts = token.split(".")
        if len(parts) != 3:
            raise ValueError("Invalid token format")
        header_b64, payload_b64, sig_b64 = parts
        signing_input = f"{header_b64}.{payload_b64}".encode("ascii")
        expected_sig = hmac.new(_get_auth_secret(), signing_input, hashlib.sha256).digest()
        actual_sig = _b64url_decode(sig_b64)
        if not hmac.compare_digest(expected_sig, actual_sig):
            raise ValueError("Invalid token signature")
        payload = json.loads(_b64url_decode(payload_b64).decode("utf-8"))
        if int(payload.get("exp", 0)) < int(time.time()):
            raise ValueError("Token expired")
        return payload
    except Exception as exc:
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail=f"Invalid or expired authentication token: {exc}",
            headers={"WWW-Authenticate": "Bearer"},
        )


class LoginRequest(BaseModel):
    username: str = Field(..., min_length=1, max_length=64)
    password: str = Field(..., min_length=1, max_length=128)


class ChangePasswordRequest(BaseModel):
    current_password: str = Field(..., min_length=1, max_length=128)
    new_password: str = Field(..., min_length=8, max_length=128)


class UserCreate(BaseModel):
    username: str = Field(..., min_length=2, max_length=64)
    full_name: str = Field(..., min_length=1, max_length=120)
    role: RoleType = "engineer"
    password: str = Field(..., min_length=8, max_length=128)
    is_active: bool = True


class UserUpdate(BaseModel):
    full_name: str = Field(..., min_length=1, max_length=120)
    role: RoleType
    is_active: bool = True
    password: Optional[str] = Field(default=None, min_length=8, max_length=128)


class UserRecord(BaseModel):
    id: int
    username: str
    full_name: str
    role: RoleType
    is_active: bool
    created_at: str
    updated_at: str


class AuthTokenResponse(BaseModel):
    access_token: str
    token_type: str = "bearer"
    expires_in: int = _TOKEN_TTL_SECONDS
    user: UserRecord


def ensure_default_admin() -> None:
    """Seed one initial admin account if the users table is empty."""
    with get_conn() as conn:
        count = conn.execute("SELECT COUNT(*) FROM users").fetchone()[0]
        if count > 0:
            return
        username = os.getenv("ADMIN_USERNAME", "admin").strip() or "admin"
        raw_pw = os.getenv("ADMIN_INITIAL_PASSWORD", "").strip()
        generated = False
        if not raw_pw:
            raw_pw = secrets.token_urlsafe(14)
            generated = True
        now = utc_now_iso()
        conn.execute(
            """
            INSERT INTO users (username, full_name, role, password_hash, is_active, created_at, updated_at)
            VALUES (?, ?, 'admin', ?, 1, ?, ?)
            """,
            (username, "System Administrator", hash_password(raw_pw), now, now),
        )
        if generated:
            cred_file = DATA_DIR / ".initial_admin_credentials.txt"
            cred_file.write_text(
                f"Initial Admin Username: {username}\nInitial Admin Password: {raw_pw}\n"
                "Change this password after logging in and delete this file.\n",
                encoding="utf-8",
            )
            print(f"[auth] Initial admin account '{username}' created. Credentials saved to {cred_file}")


def get_user_by_id(user_id: int) -> Optional[UserRecord]:
    with get_conn() as conn:
        row = conn.execute(
            "SELECT id, username, full_name, role, is_active, created_at, updated_at FROM users WHERE id = ?",
            (user_id,),
        ).fetchone()
        if not row:
            return None
        return UserRecord(
            id=row["id"],
            username=row["username"],
            full_name=row["full_name"],
            role=row["role"],
            is_active=bool(row["is_active"]),
            created_at=row["created_at"],
            updated_at=row["updated_at"],
        )


def authenticate_user(username: str, password: str) -> Optional[UserRecord]:
    with get_conn() as conn:
        row = conn.execute(
            "SELECT id, username, full_name, role, password_hash, is_active, created_at, updated_at "
            "FROM users WHERE LOWER(username) = LOWER(?)",
            (username.strip(),),
        ).fetchone()
        if not row or not bool(row["is_active"]):
            return None
        if not verify_password(password, row["password_hash"]):
            return None
        return UserRecord(
            id=row["id"],
            username=row["username"],
            full_name=row["full_name"],
            role=row["role"],
            is_active=bool(row["is_active"]),
            created_at=row["created_at"],
            updated_at=row["updated_at"],
        )


AUTH_REQUIRED = os.getenv("AUTH_REQUIRED", "false").strip().lower() in ("1", "true", "yes")


def get_current_user(
    credentials: Optional[HTTPAuthorizationCredentials] = Depends(_bearer_scheme),
) -> UserRecord:
    if not credentials or credentials.scheme.lower() != "bearer":
        if not AUTH_REQUIRED:
            return UserRecord(
                id=1,
                username="admin",
                full_name="Accurate India Instruments",
                role="admin",
                is_active=True,
                created_at="",
                updated_at="",
            )
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail="Authentication required. Please log in.",
            headers={"WWW-Authenticate": "Bearer"},
        )
    payload = decode_access_token(credentials.credentials)
    user = get_user_by_id(int(payload["sub"]))
    if not user or not user.is_active:
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail="Account is disabled or no longer exists.",
            headers={"WWW-Authenticate": "Bearer"},
        )
    return user


def require_role(*allowed_roles: RoleType) -> Callable[[UserRecord], UserRecord]:
    def _dependency(current_user: UserRecord = Depends(get_current_user)) -> UserRecord:
        if current_user.role not in allowed_roles:
            raise HTTPException(
                status_code=status.HTTP_403_FORBIDDEN,
                detail=f"Insufficient permissions. Required role: {', '.join(allowed_roles)}.",
            )
        return current_user

    return _dependency
