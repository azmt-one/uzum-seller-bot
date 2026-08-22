from __future__ import annotations

from app.admin_openapi_fbo_cancel_candidates import _should_retry_with_manager


def test_r109_retries_manager_only_after_clean_personal_auth_rejection():
    assert _should_retry_with_manager(
        source_mode="personal_seller_api",
        rows=[],
        complete=False,
        error_status=401,
    )
    assert _should_retry_with_manager(
        source_mode="personal_seller_api",
        rows=[],
        complete=False,
        error_status=403,
    )


def test_r109_does_not_retry_manager_for_route_transient_or_partial_history():
    for status in (400, 404, 422, 429, 500, None):
        assert not _should_retry_with_manager(
            source_mode="personal_seller_api",
            rows=[],
            complete=False,
            error_status=status,
        )

    assert not _should_retry_with_manager(
        source_mode="personal_seller_api",
        rows=[{"scheme": "FBO"}],
        complete=False,
        error_status=403,
    )
    assert not _should_retry_with_manager(
        source_mode="personal_seller_api",
        rows=[],
        complete=True,
        error_status=403,
    )
    assert not _should_retry_with_manager(
        source_mode="manager_session",
        rows=[],
        complete=False,
        error_status=403,
    )
