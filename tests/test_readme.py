def test_readme_exists_and_mentions_project(tmp_path):
    repo_root = tmp_path
    # point at the real README in repo for quick check
    import os
    root = os.path.abspath(os.path.join(os.path.dirname(__file__), '..'))
    readme = os.path.join(root, 'README.md')
    assert os.path.exists(readme), 'README.md should exist at project root'
    text = open(readme, encoding='utf-8').read()
    assert 'LBSNAA Dissertation Review' in text
