from fastapi import FastAPI

from fastapi.middleware.cors import CORSMiddleware

from src.api.routers.university import router
from src.config import get_config


CONFIG = get_config()


app = FastAPI()

app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "http://localhost:5174",  # React/Vite dev server
        "http://localhost:5173",  # иногда другой порт
        "http://127.0.0.1:8000",  # localhost и 127.0.0.1 разные origins
    ],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)



app.include_router(router, prefix="/api/v1")

