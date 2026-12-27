import re
from pathlib import Path

import pytest
import yaml

REPO_ROOT = Path(__file__).resolve().parents[2]
CICLO_02_ROOT = REPO_ROOT / "docs" / "vaults" / "ciclo_02"
TASK_DIR_RE = re.compile(
    r"^(s(?:0[1-9]|1[0-4])|p0[12]|pa|adm)-(ind|grp|foro|eval|proy)-[a-z0-9-]+$"
)
REQUIRED_YAML_KEYS = {
    "course_id",
    "coursework_id",
    "asignatura",
    "sesion",
    "modalidad",
    "estado",
    "fecha_limite",
}
VALID_STATES = {
    "pendiente",
    "en_progreso",
    "listo_para_subir",
    "entregado",
    "calificado",
    "vencido",
}


def test_root_structure() -> None:
    """Valida la estructura de directorios Blueprint v8.1.5."""
    required_dirs = [
        "config",
        "data",
        "docs/vaults",
        "docs/management",
        "docs/readings",
        "docs/syllabus",
        "docs/writing",
        "reports",
        "scratch",
        "scripts",
        "src",
        "tests/system",
    ]
    for d in required_dirs:
        assert (REPO_ROOT / d).is_dir(), f"Directorio requerido ausente: {d}"


def test_zero_floating_doctrine() -> None:
    """Enfuerza la Doctrina Zero Floating en la raíz."""
    forbidden_ext = {".ipynb", ".csv", ".xlsx", ".pdf", ".do", ".dta"}
    forbidden_dirs = {"writing_legacy", "deliveries", "notebooks", "vaults_legacy"}

    for item in REPO_ROOT.iterdir():
        if item.is_file() and item.suffix in forbidden_ext:
            pytest.fail(
                f"Archivo flotante detectado en raíz: {item.name}. Muévelo a una bóveda."
            )
        if item.is_dir() and item.name in forbidden_dirs:
            pytest.fail(f"Carpeta legada/prohibida detectada en raíz: {item.name}.")


def test_governance_files() -> None:
    """Valida la presencia de archivos críticos de gobernanza."""
    for f in ("AGENTS.md", "pyproject.toml"):
        assert (REPO_ROOT / f).is_file(), f"Archivo de gobernanza requerido ausente: {f}"


def test_ciclo_02_subject_layout() -> None:
    """Valida que cada materia de ciclo_02 tenga únicamente materiales/ y tareas/."""
    assert CICLO_02_ROOT.is_dir(), "Directorio ciclo_02 ausente"
    subjects = [p for p in CICLO_02_ROOT.iterdir() if p.is_dir()]
    assert subjects, "No se encontraron asignaturas en ciclo_02"
    for subj in subjects:
        subdirs = {p.name for p in subj.iterdir() if p.is_dir()}
        assert "materiales" in subdirs, f"Falta materiales/ en {subj.name}"
        assert "tareas" in subdirs, f"Falta tareas/ en {subj.name}"
        unexpected = subdirs - {"materiales", "tareas"}
        assert not unexpected, f"Subcarpetas fuera de convención en {subj.name}: {sorted(unexpected)}"


def test_ciclo_02_task_naming_and_yaml() -> None:
    """Valida nomenclatura y encabezado YAML obligatorio de cada tarea de ciclo_02."""
    for subj in CICLO_02_ROOT.iterdir():
        if not subj.is_dir():
            continue
        tareas_dir = subj / "tareas"
        if not tareas_dir.is_dir():
            continue
        for task in tareas_dir.iterdir():
            if not task.is_dir():
                continue
            assert TASK_DIR_RE.match(task.name), (
                f"Nombre de tarea fuera de convención: {subj.name}/tareas/{task.name}"
            )
            ind = task / "indicaciones.md"
            assert ind.is_file(), f"Falta indicaciones.md en {subj.name}/tareas/{task.name}"
            raw = ind.read_text(encoding="utf-8")
            match = re.match(r"^---\s*\n(.*?)\n---\s*\n", raw, flags=re.DOTALL)
            assert match, f"Falta encabezado YAML en {ind.relative_to(REPO_ROOT)}"
            meta = yaml.safe_load(match.group(1))
            assert isinstance(meta, dict), f"YAML inválido en {ind.relative_to(REPO_ROOT)}"
            missing_keys = REQUIRED_YAML_KEYS - set(meta.keys())
            assert not missing_keys, (
                f"Claves YAML faltantes en {ind.relative_to(REPO_ROOT)}: {sorted(missing_keys)}"
            )
            assert meta["estado"] in VALID_STATES, (
                f"Estado inválido '{meta['estado']}' en {ind.relative_to(REPO_ROOT)}"
            )


def test_no_broken_five_level_config_paths() -> None:
    """Evita referencias relativas rotas de 5 niveles hacia config/ dentro de tareas/."""
    bad_ref_re = re.compile(r"(?<!\.\./)\.\./\.\./\.\./\.\./\.\./config/")
    broken: list[str] = []
    for pattern in ("*.qmd", "*.html"):
        for file_path in CICLO_02_ROOT.glob(f"*/tareas/**/{pattern}"):
            if bad_ref_re.search(file_path.read_text(encoding="utf-8")):
                broken.append(str(file_path.relative_to(REPO_ROOT)))
    assert not broken, f"Rutas relativas de 5 niveles sin actualizar: {broken}"
