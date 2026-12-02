"""MOS VHU standalone Windows entry point.

Preview is for source-code GUI QA only; the frozen student application never
accepts a preview/demo CLI switch that could bypass actual Office interactions.
"""
import sys
from moslab.app import launch
if __name__=='__main__':
    is_student_exe=bool(getattr(sys,'frozen',False))
    launch(preview=not is_student_exe and '--preview' in sys.argv,
           initial_language='en' if '--en' in sys.argv else 'vi')
