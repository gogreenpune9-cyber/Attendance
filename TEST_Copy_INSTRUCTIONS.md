# TEST BUILD INSTRUCTIONS - AttendanceGen

## DO NOT MODIFY ORIGINAL CODE
- Original project at: C:\Users\SmartiAM\Attendance\
- Test copies should be made before any modifications

## Creating Test Copy
1. Copy entire Attendance folder:
   xcopy "C:\Users\SmartiAM\Attendance" "C:\Users\SmartiAM\Attendance_Test" /E /I /H /Y

2. Verify copy:
   - Check C:\Users\SmartiAM\Attendance_Test\ contains all original files
   - Ensure AttendanceGen.spec and version.py are present

## Building EXE from Test Copy
1. Navigate to test folder:
   cd C:\Users\SmartiAM\Attendance_Test

2. Build exe using existing spec:
   pyinstaller AttendanceGen.spec

3. Expected output:
   - dist\AttendanceGen_3.7.exe (or whatever version)
   - Build logs in console

## Testing the EXE
1. Run: AttendanceGen_3.7.exe
2. Test basic functions:
   - Open Form J report
   - Generate attendance register
   - Check employee lists
   - Apply leave/WFH overrides
   - Mark employees as LEFT

## Known Issues to Verify
- Grace period accumulation across month (Issue #1 in analysis)
- Weekly Off → Absorption logic (Issue #2)
- EFSR support (Issue #3)
- Policy config validation

## Rollback
- If test exe has issues, delete C:\Users\SmartiAM\Attendance_Test
- Original at C:\Users\SmartiAM\Attendance\ remains untouched
