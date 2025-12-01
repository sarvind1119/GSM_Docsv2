def test_requirements_has_core_packages():
    import os
    root = os.path.abspath(os.path.join(os.path.dirname(__file__), '..'))
    req = os.path.join(root, 'requirements.txt')
    assert os.path.exists(req), 'requirements.txt must exist'
    text = open(req, encoding='utf-8').read()
    for pkg in ('openai', 'PyMuPDF', 'pandas'):
        assert pkg in text, f'{pkg} should be listed in requirements.txt'
