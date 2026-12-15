import os
import shutil
import tempfile

from app.db.connection import reset_database_path_cache, set_database_path
from app.db.models import invalidate_requesters_cache


class IsolatedTestDBMixin:
    """Quan ly DB tam rieng cho tung TestCase, khong bao gio anh huong DB san xuat."""

    _tmp_dir = None

    @classmethod
    def setup_isolated_db(cls):
        cls._tmp_dir = tempfile.mkdtemp(prefix="qlia_test_")
        db_path = os.path.join(cls._tmp_dir, "test_print_manager.db")
        invalidate_requesters_cache()
        set_database_path(db_path, persist_config=False)

    @classmethod
    def teardown_isolated_db(cls):
        invalidate_requesters_cache()
        reset_database_path_cache()
        if cls._tmp_dir and os.path.exists(cls._tmp_dir):
            shutil.rmtree(cls._tmp_dir, ignore_errors=True)
            cls._tmp_dir = None
