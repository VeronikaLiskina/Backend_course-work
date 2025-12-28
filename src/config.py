from functools import lru_cache

from pydantic_settings import BaseSettings


class Config(BaseSettings):
    postgres_user: str
    postgres_password: str
    postgres_db: str
    postgres_host: str
    postgres_port: int

    app_auto_reload: bool = False

    class Config:
        env_file = ".env"
        case_sensitive = False

    @property
    def pg_dsn(self) -> str:
        return f"postgresql+asyncpg://{self.postgres_user}:{self.postgres_password}@{self.postgres_host}:{self.postgres_port}/{self.postgres_db}"


@lru_cache
def get_config() -> Config:
    return Config()
