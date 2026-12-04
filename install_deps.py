#!/usr/bin/env python3
import subprocess, sys

subprocess.check_call([sys.executable, '-m', 'pip', 'install', '--quiet', 'playwright', 'python-docx', 'holidays'])
subprocess.check_call([sys.executable, '-m', 'playwright', 'install', 'chromium'])
