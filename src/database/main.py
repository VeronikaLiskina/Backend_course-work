from sqlalchemy.ext.asyncio import create_async_engine, async_sessionmaker, AsyncSession

from src.config import get_config


CONFIG = get_config()

engine = create_async_engine(CONFIG.pg_dsn)
pool = async_sessionmaker(engine, expire_on_commit=False, autoflush=False)


async def get_async_db() -> AsyncSession:
    async with pool() as session:
        try:
            yield session
        finally:
            await session.close()
