from fastapi import Depends, HTTPException
from fastapi.security import HTTPBasicCredentials, HTTPBasic
from sqlalchemy import select
from sqlalchemy.ext.asyncio import AsyncSession
from starlette import status

from src.api.schemas.university import UserSchema
from src.database.main import get_async_db
from src.database.models.users import UserORM, RoleORM, UserRoleORM

security = HTTPBasic()


def verify_password(plain_password: str, stored_password: str) -> bool:
    return plain_password == stored_password


async def authenticate_user(credentials: HTTPBasicCredentials, db: AsyncSession) -> UserSchema | None:
    user = await db.scalar(
        select(UserORM).where(UserORM.username == credentials.username)
    )
    if not user:
        return None

    if not verify_password(credentials.password, user.hashed_password):
        return None

    # роль может быть None, если не назначена
    role_id = await db.scalar(
        select(RoleORM.id)
        .join(UserRoleORM, UserRoleORM.role_id == RoleORM.id)
        .where(UserRoleORM.user_id == user.id)
        .limit(1)
)
    return UserSchema(
        id=user.id,
        username=user.username,
        full_name=user.full_name,
        role_id=role_id,
    )


async def get_current_user(
    credentials: HTTPBasicCredentials = Depends(security),
    db: AsyncSession = Depends(get_async_db),
) -> UserSchema:
    user = await authenticate_user(credentials, db)
    if not user:
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail="Неверный логин или пароль",
            headers={"WWW-Authenticate": "Basic"},
        )
    return user
