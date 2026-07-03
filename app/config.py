from pydantic_settings import BaseSettings, SettingsConfigDict


class Settings(BaseSettings):
    model_config = SettingsConfigDict(
        env_prefix="APP_",
        env_file=".env",
        env_file_encoding="utf-8",
        case_sensitive=False,
    )

    db_host: str = "172.31.43.43"
    db_driver: str = "ODBC Driver 17 for SQL Server"
    env: str = "dev"

    dev_db_name: str = "BienesyServicios_dev"
    dev_db_user: str = "saDEV"
    dev_db_pass: str = "b456_g3Is7Tj"

    qa_db_name: str = "BienesyServicios_qa"
    qa_db_user: str = "saQA"
    qa_db_pass: str = "cn20Qkq69=5"

    template_path: str = "templates/AP-IA-FT-001 FORMATO SOLICITUD DE BIEN O SERVICIO..doc"

    @property
    def db_name(self) -> str:
        return self.qa_db_name if self.env == "qa" else self.dev_db_name

    @property
    def db_user(self) -> str:
        return self.qa_db_user if self.env == "qa" else self.dev_db_user

    @property
    def db_pass(self) -> str:
        return self.qa_db_pass if self.env == "qa" else self.dev_db_pass

    @property
    def database_url(self) -> str:
        return (
            f"mssql+pyodbc://{self.db_user}:{self.db_pass}"
            f"@{self.db_host}/{self.db_name}"
            f"?driver={self.db_driver.replace(' ', '+')}"
            "&TrustServerCertificate=yes"
        )


settings = Settings()
