# PyInstaller build recipe for the Grade Calculator. Build with:  pyinstaller gradecalc.spec
from PyInstaller.utils.hooks import collect_all, copy_metadata

datas = [("app.py", "."), ("grade_engine.py", "."), ("excel_report.py", ".")]
binaries = []
hiddenimports = ["grade_engine", "excel_report", "openpyxl", "xlsxwriter", "streamlit_ace"]
for pkg in ("streamlit", "streamlit_ace"):
    d, b, h = collect_all(pkg)
    datas += d
    binaries += b
    hiddenimports += h
datas += copy_metadata("streamlit")

a = Analysis(
    ["run_app.py"],
    pathex=["."],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    excludes=["tkinter", "matplotlib", "IPython", "pytest"],
)
pyz = PYZ(a.pure)
exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    name="GradeCalculator",
    console=True,  # the window shows the app is running; closing it quits the app
    upx=False,
)
