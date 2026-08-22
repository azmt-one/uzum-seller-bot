from pathlib import Path


def test_r107_command_registrar_is_in_packaged_app() -> None:
    registrar = Path("app/admin_warehouse_expenses_probe.py")
    assert registrar.is_file()
    assert not Path("admin_warehouse_expenses_probe.py").exists()

    router_source = Path("admin_loss_source_probe.py").read_text(encoding="utf-8")
    assert (
        "from app.admin_warehouse_expenses_probe import "
        "register_admin_warehouse_expenses_probe"
    ) in router_source
    assert 'Command("loss_source_warehouse_report")' in registrar.read_text(encoding="utf-8")

    docker_source = Path("Dockerfile").read_text(encoding="utf-8")
    assert "COPY --chown=sellerpro:sellerpro app /app/app" in docker_source
