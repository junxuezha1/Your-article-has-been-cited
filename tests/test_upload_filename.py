import io

import pytest

import app as app_module


@pytest.mark.parametrize("filename", ["测试论文.docx", "../../测试论文.docx", "C:\\论文\\测试论文.docx"])
def test_upload_preserves_chinese_extension_and_stays_in_input(tmp_path, monkeypatch, filename):
    monkeypatch.setattr(app_module, "RUNTIME_DIR", tmp_path)
    response = app_module.app.test_client().post(
        "/extract/upload",
        data={"files": (io.BytesIO(b"document bytes"), filename)},
        content_type="multipart/form-data",
    )
    assert response.status_code == 302
    assert list(tmp_path.rglob("*.docx")) == [tmp_path / "data/innovation/input/测试论文.docx"]
