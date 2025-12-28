# utils/pwd.py
import hashlib
from passlib.context import CryptContext

pwd_context = CryptContext(
    schemes=["bcrypt"],
    deprecated="auto",
)

def _normalize_password(password: str) -> str:
    """
    bcrypt ограничен 72 байтами. Чтобы не резать пароль и не ловить ValueError,
    делаем pre-hash (SHA-256) и кодируем в hex (64 символа ASCII).
    """
    if password is None:
        password = ""
    # sha256 hex всегда фиксированной длины и ASCII
    return hashlib.sha256(password.encode("utf-8")).hexdigest()

def hash_password(password: str) -> str:
    return pwd_context.hash(_normalize_password(password))

def verify_password(password: str, hashed_password: str) -> bool:
    return pwd_context.verify(_normalize_password(password), hashed_password)
