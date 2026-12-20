"""Rebuild the standalone Windows executable from the MIT source.

Install requirements-build.txt in a developer virtual environment first.
"""
import argparse
import sys
from pathlib import Path

def main():
    if sys.platform!='win32':raise SystemExit('Build this Windows application on Windows.')
    import PyInstaller.__main__
    source=Path(__file__).resolve().parent
    parser=argparse.ArgumentParser()
    parser.add_argument('--output',type=Path,default=source/'dist')
    parser.add_argument('--work',type=Path,default=source/'.build')
    args=parser.parse_args()
    args.output.mkdir(parents=True,exist_ok=True)
    args.work.mkdir(parents=True,exist_ok=True)
    PyInstaller.__main__.run([
        str(source/'app.py'),'--name','BillBridge','--onefile','--windowed','--noupx',
        '--noconfirm','--log-level','WARN','--add-data',str(source/'ocr_windows.ps1')+':.',
        '--distpath',str(args.output.resolve()),'--workpath',str((args.work/'build').resolve()),
        '--specpath',str(args.work.resolve()),
    ])

if __name__=='__main__':main()
