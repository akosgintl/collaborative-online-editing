"""Configuration loading and validation via pydantic-settings.

All settings are read from environment variables (prefix ``COLLAB_``) and/or a
``.env`` file. See ``.env.example`` for the full list.
"""

from __future__ import annotations

from pathlib import Path
from typing import Literal

from pydantic import Field, model_validator
from pydantic_settings import BaseSettings, SettingsConfigDict

from .errors import ConfigError


class Settings(BaseSettings):
    """Strongly-typed application configuration."""

    model_config = SettingsConfigDict(
        env_prefix="COLLAB_",
        env_file=".env",
        env_file_encoding="utf-8",
        extra="ignore",
        case_sensitive=False,
    )

    # --- Azure AD / Entra ID -------------------------------------------------
    # tenant_id / client_id are only needed for the MSAL flows; they are optional
    # when a pre-generated access_token is supplied.
    tenant_id: str | None = Field(default=None, description="Entra ID tenant GUID or domain")
    client_id: str | None = Field(default=None, description="App registration (client) ID")
    client_secret: str | None = Field(default=None, description="App client secret value")
    certificate_path: Path | None = Field(default=None, description="PEM private key path")
    certificate_thumbprint: str | None = Field(default=None, description="Cert SHA-1 thumbprint")
    # A pre-generated Graph bearer token (Graph Explorer / `az`); bypasses MSAL.
    access_token: str | None = Field(default=None, description="Pre-generated Graph access token")

    authority_host: str = Field(default="https://login.microsoftonline.com")
    graph_base_url: str = Field(default="https://graph.microsoft.com/v1.0")
    graph_scope: str = Field(default="https://graph.microsoft.com/.default")

    # --- SharePoint target ---------------------------------------------------
    sharepoint_host: str = Field(..., description="e.g. contoso.sharepoint.com")
    site_path: str = Field(default="/", description="Server-relative site path, e.g. /sites/Collab")
    library_name: str = Field(default="Documents", description="Document library display name")
    target_folder: str | None = Field(default=None, description="Optional sub-folder in the library")

    # --- Mail ----------------------------------------------------------------
    mail_sender: str | None = Field(default=None, description="UPN of mailbox that sends invites")

    # --- Behaviour -----------------------------------------------------------
    invite_role: Literal["read", "write"] = Field(default="write")
    graph_send_invitation: bool = Field(default=False)
    require_sign_in: bool = Field(default=True)

    # --- Local dirs ----------------------------------------------------------
    session_dir: Path = Field(default=Path("./sessions"))
    download_dir: Path = Field(default=Path("./downloads"))

    # --- Misc ----------------------------------------------------------------
    log_level: str = Field(default="INFO")
    request_timeout: int = Field(default=60, description="HTTP timeout in seconds")
    max_retries: int = Field(default=3)

    @model_validator(mode="after")
    def _validate_credentials(self) -> "Settings":
        # Static-token mode short-circuits all MSAL credential requirements.
        if self.access_token:
            return self

        has_secret = bool(self.client_secret)
        has_cert = bool(self.certificate_path and self.certificate_thumbprint)
        if has_secret and has_cert:
            raise ConfigError(
                "Provide EITHER client_secret OR a certificate (path + thumbprint), not both."
            )
        if not has_secret and not has_cert:
            raise ConfigError(
                "No credentials configured: set COLLAB_ACCESS_TOKEN (pre-generated token), "
                "or COLLAB_CLIENT_SECRET, or both COLLAB_CERTIFICATE_PATH and "
                "COLLAB_CERTIFICATE_THUMBPRINT."
            )
        if not self.tenant_id or not self.client_id:
            raise ConfigError(
                "MSAL auth requires COLLAB_TENANT_ID and COLLAB_CLIENT_ID "
                "(or supply COLLAB_ACCESS_TOKEN to skip MSAL)."
            )
        return self

    @property
    def authority(self) -> str:
        return f"{self.authority_host.rstrip('/')}/{self.tenant_id}"

    @property
    def uses_certificate(self) -> bool:
        return bool(self.certificate_path and self.certificate_thumbprint)

    @property
    def uses_static_token(self) -> bool:
        return bool(self.access_token)

    def normalized_site_path(self) -> str:
        """Return site path without leading/trailing slashes (``""`` for root)."""
        return self.site_path.strip("/")


def load_settings(**overrides: object) -> Settings:
    """Load settings, surfacing validation problems as :class:`ConfigError`."""
    try:
        return Settings(**overrides)  # type: ignore[arg-type]
    except ConfigError:
        raise
    except Exception as exc:  # pydantic ValidationError, etc.
        raise ConfigError(f"Invalid configuration: {exc}") from exc
