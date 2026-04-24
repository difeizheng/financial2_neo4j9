"""
Configuration for Financial Knowledge Graph System.
"""
from pydantic_settings import BaseSettings
from functools import lru_cache


class Settings(BaseSettings):
    """Application settings loaded from environment variables."""

    # Neo4j Configuration
    NEO4J_URI: str = "bolt://localhost:7687"
    NEO4J_USERNAME: str = "neo4j"
    NEO4J_PASSWORD: str = "password"

    # API Configuration
    API_HOST: str = "0.0.0.0"
    API_PORT: int = 8000
    API_DEBUG: bool = True

    # LLM Configuration
    ANTHROPIC_API_KEY: str = ""
    ANTHROPIC_MODEL: str = "claude-3-opus-20240229"

    # 百炼 (阿里云) Configuration
    BAILIAN_API_KEY: str = ""
    BAILIAN_BASE_URL: str = "https://dashscope.aliyuncs.com/api/v1"
    BAILIAN_MODEL: str = "qwen-max"
    LLM_PROVIDER: str = "bailian"

    # File Storage
    UPLOAD_DIR: str = "./uploads"
    MAX_FILE_SIZE_MB: int = 100

    # Parser Settings
    DEFAULT_CONFIDENCE_THRESHOLD: float = 0.8
    LLM_VALIDATION_ENABLED: bool = True

    # Application Settings
    APP_DEBUG: bool = False
    APP_LOG_LEVEL: str = "INFO"
    MAX_UPLOAD_SIZE: str = "50MB"
    BATCH_SIZE: int = 1000
    MAX_WORKERS: int = 4
    USE_PARALLEL_PROCESSING: bool = True

    class Config:
        env_file = ".env"
        env_file_encoding = "utf-8"


@lru_cache()
def get_settings() -> Settings:
    """Get cached settings instance."""
    return Settings()


# Export config instance
config = get_settings()
