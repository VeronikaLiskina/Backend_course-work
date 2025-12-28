from sqlalchemy import String, BigInteger, ForeignKey
from sqlalchemy.orm import Mapped, mapped_column
from sqlalchemy import String
from sqlalchemy.orm import relationship

from src.database.models.main import Base, int_pk, time_created


class RoleORM(Base):
    __tablename__ = "roles"

    id: Mapped[int_pk]

    title: Mapped[str] = mapped_column(
        String(255), unique=True, nullable=False
    )
    value: Mapped[str] = mapped_column(
        String(255), unique=True, nullable=False
    )


class UserRoleORM(Base):
    __tablename__ = "user_roles"

    id: Mapped[int_pk]

    user_id = mapped_column(ForeignKey("users.id"), primary_key=True)
    role_id = mapped_column(ForeignKey("roles.id"), primary_key=True)

    user = relationship("UserORM", back_populates="roles")
    role = relationship("RoleORM")


class UserORM(Base):
    __tablename__ = "users"

   
    id: Mapped[int_pk]
    full_name: Mapped[str] = mapped_column(String, nullable=False)
    username: Mapped[str] = mapped_column(String, unique=True, nullable=False)
    hashed_password: Mapped[str] = mapped_column(String, nullable=False)

    roles = relationship("UserRoleORM", back_populates="user")