"""Official JLU brand asset loader and SHA-256 anti-tampering verifier."""

from __future__ import annotations

import hashlib
import json
from dataclasses import dataclass
from pathlib import Path


class BrandIntegrityError(RuntimeError):
    """Raised when an official JLU brand asset is missing or fails SHA-256 verification."""


@dataclass(frozen=True)
class BrandAsset:
    key: str
    path: Path
    sha256: str
    description: str
    width: int | None = None
    height: int | None = None
    aspect_ratio: float | None = None


def default_brand_dir() -> Path:
    """Resolve the repository's brand/jlu directory."""
    return Path(__file__).resolve().parents[2] / "brand" / "jlu"


REQUIRED_ASSET_KEYS = (
    "emblem_blue",
    "emblem_white",
    "wordmark_blue",
    "wordmark_black",
    "wordmark_white",
    "college_emblem",
    "college_wordmark",
    "motto_left",
    "motto_right",
    "campus_gate",
    "campus_monument",
)


class BrandRegistry:
    """Loads and cryptographically verifies official JLU brand assets."""

    def __init__(self, brand_dir: Path | None = None) -> None:
        self.brand_dir = (brand_dir or default_brand_dir()).resolve()
        manifest_path = self.brand_dir / "manifest.json"
        if not manifest_path.is_file():
            raise BrandIntegrityError(f"Brand manifest missing: {manifest_path}")
        raw = json.loads(manifest_path.read_text(encoding="utf-8"))
        for req_field in ("official_blue_hex", "institution", "institution_en", "assets"):
            if not raw.get(req_field):
                raise BrandIntegrityError(f"Brand manifest missing required field: {req_field}")
        if not isinstance(raw["assets"], dict):
            raise BrandIntegrityError("Brand manifest field 'assets' must be a mapping")
        self.official_blue_hex: str = str(raw["official_blue_hex"])
        self.institution: str = str(raw["institution"])
        self.institution_en: str = str(raw["institution_en"])
        self.college: str = str(raw.get("college", ""))
        self._assets: dict[str, BrandAsset] = {}
        for key, item in raw["assets"].items():
            if not isinstance(item, dict) or not item.get("path") or not item.get("sha256"):
                raise BrandIntegrityError(f"Brand asset {key!r} must specify 'path' and 'sha256'")
            resolved = (self.brand_dir / item["path"]).resolve()
            if not resolved.is_relative_to(self.brand_dir):
                raise BrandIntegrityError(
                    f"Brand asset {key!r} path escapes brand directory: {item['path']!r}"
                )
            self._assets[key] = BrandAsset(
                key=key,
                path=resolved,
                sha256=str(item["sha256"]),
                description=str(item.get("description", "")),
                width=item.get("width"),
                height=item.get("height"),
                aspect_ratio=item.get("aspect_ratio"),
            )
        missing = [k for k in REQUIRED_ASSET_KEYS if k not in self._assets]
        if missing:
            raise BrandIntegrityError(f"Brand manifest missing required asset keys: {', '.join(missing)}")

    @property
    def keys(self) -> tuple[str, ...]:
        return tuple(self._assets.keys())

    def get(self, key: str, *, verify: bool = True) -> BrandAsset:
        if key not in self._assets:
            raise BrandIntegrityError(f"Unknown brand asset key: {key!r}")
        asset = self._assets[key]
        if verify:
            self.verify_asset(asset)
        return asset

    def verify_asset(self, asset: BrandAsset) -> None:
        if not asset.path.is_file():
            raise BrandIntegrityError(f"Brand asset missing on disk: {asset.key} ({asset.path})")
        actual = hashlib.sha256(asset.path.read_bytes()).hexdigest()
        if actual != asset.sha256:
            raise BrandIntegrityError(
                f"Brand asset SHA-256 mismatch for {asset.key}: expected {asset.sha256}, got {actual}"
            )

    def verify_all(self) -> list[str]:
        """Verify all manifest assets; returns list of error messages (empty means pass)."""
        errors: list[str] = []
        for asset in self._assets.values():
            try:
                self.verify_asset(asset)
            except BrandIntegrityError as exc:
                errors.append(str(exc))
        return errors

    def known_image_hashes(self) -> dict[str, BrandAsset]:
        """Return sha256 -> BrandAsset map for all raster brand assets."""
        return {
            asset.sha256: asset
            for asset in self._assets.values()
            if asset.aspect_ratio is not None
        }
