"""Workflow rendering and send selection contracts; no real email is sent."""
from html.parser import HTMLParser
from unittest.mock import Mock

import pandas as pd
import pytest
import app as module


class Document(HTMLParser):
    def __init__(self, html):
        super().__init__()
        self.elements = []
        self.feed(html)

    def handle_starttag(self, tag, attrs):
        self.elements.append((tag, dict(attrs)))
        assert len([k for k, _ in attrs]) == len(set(k for k, _ in attrs)), (tag, attrs)


@pytest.fixture
def workspace(tmp_path, monkeypatch):
    monkeypatch.setattr(module, 'RUNTIME_DIR', tmp_path)
    monkeypatch.setattr(module, 'load_config', lambda: {})
    monkeypatch.setattr(module, 'task_status', {'running': False, 'stage': '', 'progress': '', 'log': []})
    monkeypatch.setattr(module, 'repair_citing_authors_from_input', lambda *a: None)
    monkeypatch.setattr(module, 'scholar_catalog_summary', lambda *a: {})
    data = tmp_path / 'data' / 'innovation'
    data.mkdir(parents=True)
    rows = [dict(title='教育研究', authors="O'Brien 张", corresponding_author="O'Brien 张", matched_name="O'Brien 张", email=email, source_file='article.docx', article_title='来源文章', article_authors='李四', journal='教育研究', doc_type='J', year='2025', lookup_source='本地库') for email in ['one@example.edu', 'two@example.edu']]
    pd.DataFrame(rows).to_csv(data / 'references.csv', index=False)
    pd.DataFrame(rows).to_csv(data / 'authors_emails.csv', index=False)
    pd.DataFrame([dict(rows[0], email='', lookup_status='同名待核对', lookup_candidates='示例大学')]).to_csv(data / 'failed_lookup.csv', index=False)
    return module.app.test_client()


def test_all_pages_render_with_empty_and_populated_data(workspace, tmp_path):
    for journal in ['innovation', 'csu_social']:
        for path in ['/extract', '/lookup', '/send', '/config']:
            response = workspace.get(path + '?journal=' + journal)
            assert response.status_code == 200
            doc = Document(response.get_data(as_text=True))
            ids = [a['id'] for _, a in doc.elements if 'id' in a]
            assert len(ids) == len(set(ids))
            assert len([1 for tag, a in doc.elements if tag == 'h1']) == 1
            for tag, a in doc.elements:
                if tag == 'label' and 'for' in a:
                    assert a['for'] in ids


def test_home_opens_import_and_preserves_journal(workspace):
    response = workspace.get('/?journal=csu_social')
    assert response.status_code == 302
    assert response.headers['Location'] == '/extract?journal=csu_social'


def test_recipient_selection_starts_empty_and_mail_is_sandboxed(workspace):
    doc = Document(workspace.get('/send').get_data(as_text=True))
    selections = [a for tag, a in doc.elements if tag == 'input' and a.get('type') == 'checkbox']
    assert selections and all('checked' not in a for a in selections)
    assert any(tag == 'button' and a.get('id') == 'sendBtn' and 'disabled' in a for tag, a in doc.elements)
    assert any(tag == 'iframe' and a.get('sandbox') == '' for tag, a in doc.elements)


def test_empty_selection_never_sends_to_everyone(workspace, monkeypatch):
    thread = Mock()
    monkeypatch.setattr(module.threading, 'Thread', thread)
    response = workspace.post('/send/run', data={})
    assert response.status_code == 302
    thread.assert_not_called()
    assert '请先勾选' in workspace.get('/send').get_data(as_text=True)


def test_only_selected_valid_recipients_are_sent(workspace, monkeypatch):
    sent = Mock()
    monkeypatch.setattr(module, 'send_emails', sent)
    class ImmediateThread:
        def __init__(self, target, **kwargs): self.target = target
        def start(self): self.target()
    monkeypatch.setattr(module.threading, 'Thread', ImmediateThread)
    workspace.post('/send/run', data={'selected_emails[]': ['two@example.edu', 'unknown@example.edu']})
    sent.assert_called_once()
    assert [r['email'] for r in sent.call_args.args[0]] == ['two@example.edu']


def test_busy_task_keeps_controls_disabled(workspace, monkeypatch):
    monkeypatch.setitem(module.task_status, 'running', True)
    doc = Document(workspace.get('/send').get_data(as_text=True))
    assert any(a.get('id') == 'sendBtn' and a.get('data-running') == 'true' and 'disabled' in a for _, a in doc.elements)


@pytest.mark.parametrize('journal', ['innovation', 'csu_social'])
def test_empty_workspace_shows_packaged_template_without_fake_recipients(workspace, tmp_path, journal):
    csv = tmp_path / 'data' / journal / 'authors_emails.csv'
    csv.unlink(missing_ok=True)
    doc = Document(workspace.get('/send?journal=' + journal).get_data(as_text=True))
    frame = next(a for tag, a in doc.elements if tag == 'iframe')
    assert frame['title'] == '本刊通知模板示例（待填信息）'
    assert module.JOURNALS[journal]['intro'] in frame['srcdoc']
    assert '很荣幸地通知您：本刊刊发文章引用了您的研究成果。有关信息如下：' in frame['srcdoc']
    assert '【作者姓名】' in frame['srcdoc']
    assert '【被引论文标题】' in frame['srcdoc']
    assert not any(a.get('class') == 'recipient-check' for _, a in doc.elements)
    assert not any(a.get('action') == '/send/run' for _, a in doc.elements)
    assert not csv.exists()


@pytest.mark.parametrize('override', [None, '<p>已经确认的定制正文</p>'])
def test_actual_email_body_matches_visible_preview(workspace, tmp_path, monkeypatch, override):
    import json
    import send_emails as mail
    if override is not None:
        (tmp_path / 'data/innovation/email_overrides.json').write_text(json.dumps({'one@example.edu': override}))
    doc = Document(workspace.get('/send').get_data(as_text=True))
    preview = next(a['srcdoc'] for tag, a in doc.elements if tag == 'iframe')
    smtp = Mock()
    monkeypatch.setattr(mail, '_connect_smtp', lambda config: smtp)
    monkeypatch.setattr(module, 'load_config', lambda: {'smtp': {'username': 'sender@example.edu'}})
    class ImmediateThread:
        def __init__(self, target, **kwargs): self.target = target
        def start(self): self.target()
    monkeypatch.setattr(module.threading, 'Thread', ImmediateThread)
    workspace.post('/send/run', data={'selected_emails[]': ['one@example.edu']})
    smtp.send_message.assert_called_once()
    message = smtp.send_message.call_args.args[0]
    actual = next(part.get_payload(decode=True).decode('utf-8') for part in message.walk() if part.get_content_type() == 'text/html')
    assert actual == preview
    if override is None:
        assert '【作者姓名】' not in actual
        assert '教育研究' in actual
    else:
        assert actual == override
