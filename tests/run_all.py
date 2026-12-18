"""Run every browser test in order. Exit code 1 if any check fails."""
import subprocess, sys, pathlib
here = pathlib.Path(__file__).parent
bad = 0
for t in ['test_intake_marking.py', 'test_names.py', 'test_roundtrip.py', 'test_select_box.py', 'test_position_count.py', 'test_certificates.py', 'test_combined.py', 'test_skills.py', 'test_summary.py', 'test_timeline_solo.py']:
    print(f'\n== {t}')
    bad |= subprocess.call([sys.executable, str(here / t)], cwd=here)
sys.exit(bad)
