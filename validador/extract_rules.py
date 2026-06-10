import re
import sys

def extract():
    with open(r'c:\WORK JP\FONDO FINANCIERO\VALIDACION\reglas_controles_rped.txt', 'r', encoding='utf-8') as f:
        text = f.read()
    
    blocks = text.split('--- Regla para Variable No.')
    out = []
    for block in blocks[1:]:
        lines = block.strip().split('\n')
        var_match = re.match(r'^\s*(\d+):', lines[0])
        if var_match:
            var_id = var_match.group(1)
            val = ''
            err = ''
            for line in lines:
                if line.startswith('VALIDACIONES:'): val = line.replace('VALIDACIONES:', '').strip()
                if line.startswith('Descripción del error o warning:'): err = line.replace('Descripción del error o warning:', '').strip()
            if val:
                out.append(f'VAR {var_id}: {val}\nERR: {err}\n')
    
    with open(r'c:\WORK JP\FONDO FINANCIERO\VALIDACION\extracted_rules.txt', 'w', encoding='utf-8') as f:
        f.write('\n'.join(out))

if __name__ == '__main__':
    extract()
