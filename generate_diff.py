import sys
import difflib

def add_log_fn_to_call(line: str) -> str:
    if "def ecrire_cellule" in line:
        return line
    idx = line.find("ecrire_cellule(")
    if idx == -1:
        return line
    if "log_fn=" in line[idx:]:
        return line
    
    depth = 0
    in_string = None
    for i in range(idx + len("ecrire_cellule"), len(line)):
        c = line[i]
        if in_string:
            if c == in_string:
                if line[i-1] != '\\':
                    in_string = None
            continue
        elif c in ("'", '"'):
            in_string = c
            continue
            
        if c == '(':
            depth += 1
        elif c == ')':
            depth -= 1
            if depth == 0:
                return line[:i] + ", log_fn=log_fn" + line[i:]
    return line

def refactor_content(content: str) -> str:
    lines = content.splitlines()
    new_lines = []
    
    for line in lines:
        if "ecrire_cellule(" in line:
            new_line = add_log_fn_to_call(line)
            new_lines.append(new_line)
        else:
            new_lines.append(line)
            
    return "\n".join(new_lines) + ("\n" if content.endswith("\n") else "")

if __name__ == "__main__":
    with open("easyOHADA.py", "r", encoding="utf-8") as f:
        original = f.read()
        
    modified = refactor_content(original)
    
    with open("easyOHADA.py", "w", encoding="utf-8") as f:
        f.write(modified)
    
    diff = list(difflib.unified_diff(
        original.splitlines(),
        modified.splitlines(),
        fromfile="easyOHADA.py (original)",
        tofile="easyOHADA.py (modified)",
        lineterm=""
    ))
    
    print(f"Modifications écrites avec succès dans easyOHADA.py ({len(diff)} lignes de diff).")
    print("\n".join(diff))
