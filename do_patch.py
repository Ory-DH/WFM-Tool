import re

with open('/patch_opt_tab.py', 'r') as f:
    tab_code = f.read()

from patch_opt_logic import build_run_opt_thread
logic_code = build_run_opt_thread()

with open('/wfm_app.py', 'r') as f:
    orig = f.read()

# Insert right before   if __name__ == "__main__":
insertion_point = "if __name__ == \"__main__\":"
if insertion_point in orig:
    part1 = orig.split(insertion_point)[0]
    part2 = insertion_point + orig.split(insertion_point)[1]
    
    new_content = part1 + tab_code + "\n\n" + logic_code + "\n\n" + part2
    
    with open('/wfm_app.py', 'w') as f:
        f.write(new_content)
    print("Patched successfully")
else:
    print("Could not find insertion point")
