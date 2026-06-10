"""Reglas Variables 0-62 del Excel Controles RPED"""
import datetime

def calcular_edad(fn_str, fc_str):
    if not fn_str or not fc_str or fn_str.startswith('18'): return None
    try:
        fn=datetime.datetime.strptime(fn_str,'%Y-%m-%d'); fc=datetime.datetime.strptime(fc_str,'%Y-%m-%d')
        m=(fc.year-fn.year)*12+fc.month-fn.month
        if fc.day<fn.day: m-=1
        if m<0: return None
        return m//12, m
    except: return None

COM_NO_REALIZ=['1800-01-01','1805-01-01','1810-01-01','1825-01-01','1830-01-01','1835-01-01']
COM_VALIDOS=COM_NO_REALIZ+['1845-01-01']

def fv(f): return f>='1900-01-02' and f[:2]!='18' and f!=''
def tf(v):
    try: return float(v)
    except: return None

def reglas_parte1(campos, nl, fc, id_pac=''):
    e=[]
    def err(c,m): e.append(f"Línea {nl}|{c}|{id_pac}|{m}")
    def v(i): return campos[i].strip() if i<len(campos) else ""
    
    ed=calcular_edad(v(9),fc); a=ed[0] if ed else -1; ms=ed[1] if ed else -1
    sx=v(10).upper(); fn=v(9)

    # Var 0: Tipo registro=2
    if v(0)!='' and v(0)!='2': err("Error-V0","Tipo de registro debe ser 2")
    
    # Var 9: No nula, no comodín, < fecha corte
    if v(9)=='': err("Error020","Fecha nacimiento requerida")
    elif v(9)<'1900-01-01' and v(9)!='': err("Error677","Fecha nacimiento no válida o comodín no permitido")
    elif v(9)>fc: err("Error120","Fecha nacimiento mayor a fecha de corte")

    # Var 14: Gestante
    if v(14) in ['1','2','21'] and sx!='F': err("Error030","Si Gestante=1,2,21 sexo debe ser F")
    if (a<10 or a>=60) and a>=0 and v(14)!='0' and v(14)!='': err("Error222","Si edad<10 o >=60, Gestante debe ser 0")
    if v(14)=='0' and sx=='F' and 10<=a<60: err("Error223","Mujer 10-59 años, Gestante no debe ser 0")
    if v(14)!='1' and v(14)!='' and (v(23) not in ['0',''] or v(35) not in ['0',''] or v(59) not in ['0',''] or v(60) not in ['0',''] or v(61) not in ['0',''] or v(33) not in ['1845-01-01',''] or v(56) not in ['1845-01-01',''] or v(58) not in ['1845-01-01','']): err("Error244","Si no es gestante(1), variables prenatales deben ser 0/1845-01-01")
    if v(14)=='1' and (v(23)=='0' or v(35)=='0' or v(59)=='0' or v(60)=='0' or v(61)=='0' or v(33)=='1845-01-01' or v(56)=='1845-01-01' or v(58)=='1845-01-01'): err("Error379","Si es gestante(1), variables prenatales no deben ser 0/1845-01-01")

    # Var 15,17,26,39,41,74,115,116: Solo 0
    for vi,nm in [(15,"Sífilis"),(17,"Hipotiroidismo"),(26,"Cáncer Cérvix"),(39,"DPT"),(41,"Neumococo"),(74,"Preservativos ITS"),(115,"Tto sífilis gest"),(116,"Tto sífilis cong")]:
        if v(vi)!='' and v(vi)!='0': err(f"Error-V{vi}",f"Solo permite 0 - {nm}")

    # Var 16: Mini mental
    if v(16) in ['4','5'] and v(52)<='1900-01-01': err("Error503","Si mini-mental=4,5 debe registrar fecha valoración integral")
    if v(16) not in ['0','4','5','21','']: err("Error504","Valores permitidos mini-mental: 0,4,5,21")
    if v(16) in ['4','5','21'] and a>=0 and a<60: err("Error227","Mini-mental aplica a >=60 años")
    if v(16)=='0' and a>=60: err("Error227","Si >=60 años, mini-mental no debe ser 0")

    # Var 18: Sintomático respiratorio
    if v(18)=='1' and (v(113)=='4' or v(112)=='1845-01-01'): err("Error232","Si sintomático resp, baciloscopia≠4 y fecha≠1845")
    if v(18)=='2' and (v(113)!='4' or v(112)!='1845-01-01'): err("Error506","Si no sintomático resp(2), baciloscopia=4 y fecha=1845")
    if v(18)=='21' and (v(113)!='21' or v(112)!='1800-01-01'): err("Error507","Si sint.resp=21, baciloscopia=21 y fecha=1800")

    # Var 19: Tabaco
    if a>=0 and a<12 and v(19)!='98': err("Error508","Edad<12, tabaco debe ser 98")

    # Var 20,21,25: Solo 21
    for vi,nm in [(20,"Lepra"),(21,"Obesidad/Desnutrición"),(25,"Enfermedad Mental")]:
        if v(vi)!='' and v(vi)!='21': err(f"Error-V{vi}",f"Solo permite 21 - {nm}")

    # Var 22: Tacto rectal
    if v(22) in ['4','5','21'] and sx!='M': err("Error037","Tacto rectal 4,5,21 requiere sexo M")
    if a>=0 and a<40 and sx=='M' and (v(22)!='0' or v(64)!='1845-01-01'): err("Error038","Hombre<40, tacto rectal=0 y fecha=1845")
    if fv(v(64)) and v(22) not in ['4','5']: err("Error237","Si fecha tacto válida, resultado debe ser 4 o 5")
    if v(22)=='21' and v(64) not in COM_NO_REALIZ: err("Error512","Si tacto=21, fecha debe ser comodín no realización")
    if sx=='F' and (v(22)!='0' or v(64)!='1845-01-01'): err("Error513","Sexo F: tacto=0 y fecha=1845")
    if v(22) not in ['0','4','5','21','']: err("Error514","Valores tacto rectal: 0,4,5,21")

    # Var 23: Ácido fólico preconcepcional
    if v(23) not in ['0','1','2','21','']: err("Error515","Valores ácido fólico prec: 0,1,2,21")

    # Var 24: Sangre oculta
    if fv(v(67)) and v(24) not in ['4','5','6']: err("Error516","Si fecha sangre oculta válida, resultado debe ser 4,5,6")
    if v(67) in COM_NO_REALIZ and (a<50 or a>76 or v(24)!='21') and a>=0: err("Error517","Si fecha sangre oculta comodín y edad fuera 50-75, resultado=21")
    if v(67)=='1845-01-01' and (v(24)!='0'): err("Error518","Si fecha sangre oculta=1845, resultado=0")
    if v(24) not in ['0','4','5','6','21','']: err("Error519","Valores sangre oculta: 0,4,5,6,21")

    # Var 27,28: Agudeza visual
    for vi in [27,28]:
        lado="izq" if vi==27 else "der"
        ec="524" if vi==27 else "528"
        if v(vi) in ['3','4','5','6','7','8','9'] and v(62)<='1900-01-01': err(f"Error{ec}",f"Agudeza {lado} requiere fecha válida")
        if v(62) in COM_NO_REALIZ and v(vi)!='21': err(f"Error{'525' if vi==27 else '529'}",f"Si fecha agudeza comodín, resultado {lado}=21")
        if a>=0 and a<3 and (v(vi)!='0' or v(62)!='1845-01-01'): err(f"Error{'526' if vi==27 else '530'}",f"Edad<3: agudeza {lado}=0 y fecha=1845")
        if v(vi) not in ['0','3','4','5','6','7','8','9','21','']: err(f"Error{'527' if vi==27 else '531'}",f"Valores agudeza {lado}: 0,3-9,21")

    # Var 29,31: Fechas peso/talla > corte y > nacimiento
    for vi,nm in [(29,"peso"),(31,"talla")]:
        if fv(v(vi)) and v(vi)>fc: err(f"Error{'121' if vi==29 else '122'}",f"Fecha {nm} > fecha corte")
        if v(vi)!='1800-01-01' and v(vi)!='' and fv(v(vi)) and fv(fn) and v(vi)<=fn: err(f"Error{'171' if vi==29 else '172'}",f"Fecha {nm} <= fecha nacimiento")

    # Var 30: Peso
    if v(30)=='999' and v(29)!='1800-01-01': err("Error041","Si peso=999, fecha peso=1800")
    # Rangos peso por edad
    p=tf(v(30))
    if p and p!=999 and fv(v(29)):
        ea=calcular_edad(fn,v(29))
        if ea:
            ay,am=ea
            if am<24 and (p<1 or p>15): err("Error680","Peso fuera de rango para <2 años (1-15kg)")
            elif 2<=ay<5 and (p<3 or p>25): err("Error681","Peso fuera de rango para 2-4 años (3-25kg)")
            elif 5<=ay<13 and (p<9 or p>80): err("Error682","Peso fuera de rango para 5-12 años (9-80kg)")
            elif 13<=ay<18 and (p<30 or p>80): err("Error683","Peso fuera de rango para 13-17 años (30-80kg)")
            elif ay>=18 and (p<35 or p>250): err("Error684","Peso fuera de rango para >=18 años (35-250kg)")

    # Var 32: Talla
    if v(32)=='999' and v(31)!='1800-01-01': err("Error043","Si talla=999, fecha talla=1800")
    t=tf(v(32))
    if t and t!=999 and fv(v(31)):
        ea=calcular_edad(fn,v(31))
        if ea:
            ay,am=ea
            if am<24 and (t<40 or t>100): err("Error685","Talla fuera de rango <2 años (40-100cm)")
            elif 2<=ay<5 and (t<70 or t>110): err("Error686","Talla fuera de rango 2-4 años (70-110cm)")
            elif 5<=ay<13 and (t<80 or t>225): err("Error687","Talla fuera de rango 5-12 años (80-225cm)")
            elif 13<=ay<18 and (t<130 or t>225): err("Error688","Talla fuera de rango 13-17 años (130-225cm)")
            elif ay>=18 and (t<130 or t>225): err("Error689","Talla fuera de rango >=18 años (130-225cm)")

    # Var 33: Fecha probable parto
    if fv(v(33)) and fv(fn) and v(33)<=fn: err("Error170","Fecha probable parto <= fecha nacimiento")
    if fv(v(33)) and fv(v(56)) and v(33)<=v(56): err("Error243","Fecha probable parto <= primera consulta prenatal")

    # Var 34: País
    if v(34)=='170' and v(3) in ['CE','PA','CD','PE','SC','DE']: err("Error532","País 170 no coherente con tipo ID extranjero")

    # Var 35: Riesgo gestacional
    if v(35) not in ['0','4','5','21','']: err("Error533","Valores riesgo gestacional: 0,4,5,21")
    if v(35) in ['4','5'] and v(56)<'1900-01-01' and v(58)<'1900-01-01': err("Error534","Si riesgo gest=4,5 debe tener fecha control prenatal")

    # Var 36: Colonoscopia
    if fv(v(66)) and v(36) in ['0','21']: err("Error535","Si fecha colonoscopia válida, registrar resultado")
    if v(66) in COM_NO_REALIZ and (a<50 or a>75) and a>=0 and v(36)!='21': err("Error536","Si fecha colonoscopia comodín y edad fuera 50-75, resultado=21")
    if v(66)=='1845-01-01' and v(36)!='0': err("Error537","Si fecha colonoscopia=1845, resultado=0")
    if v(36) not in ['0','2','3','4','5','6','21','']: err("Error538","Valores colonoscopia: 0,2,3,4,5,6,21")

    # Var 37: Tamizaje auditivo
    if v(37) in ['4','5'] and v(69)<='1900-01-01': err("Error539","Si tamizaje auditivo=4,5 debe registrar fecha")
    if v(37) not in ['0','4','5','21','']: err("Error540","Valores tamizaje auditivo: 0,4,5,21")
    if v(37)=='21' and v(69) not in COM_NO_REALIZ: err("Error542","Si tamizaje auditivo=21, fecha debe ser comodín")

    # Var 38: Tamizaje visual neonatal
    if v(38) in ['4','5'] and v(75)<='1900-01-01': err("Error543","Si tamizaje visual=4,5 debe registrar fecha")
    if v(38) not in ['0','4','5','21','']: err("Error544","Valores tamizaje visual: 0,4,5,21")
    if v(38)=='21' and v(75) not in COM_NO_REALIZ: err("Error546","Si tamizaje visual=21, fecha debe ser comodín")

    # Var 40: VALE
    if v(40) in ['4','5'] and (a>=13 or v(63)<='1900-01-01'): err("Error548","VALE=4,5 requiere edad<13 y fecha válida")
    if v(40) not in ['0','4','5','21','']: err("Error549","Valores VALE: 0,4,5,21")
    if v(40)=='0' and a>=0 and a<13 and v(63)!='1845-01-01': err("Error550","Si VALE=0 y edad<13, fecha debe ser 1845")
    if v(40)=='21' and (a>=13 or v(63) not in COM_NO_REALIZ): err("Error551","Si VALE=21, edad<13 y fecha comodín")

    # Var 42: Hepatitis C
    if fv(v(110)) and v(42) in ['0','21']: err("Error553","Si fecha HepC válida, registrar resultado")
    if v(110) in COM_NO_REALIZ and v(42)!='21': err("Error554","Si fecha HepC comodín, resultado=21")
    if v(110)=='1845-01-01' and v(42)!='0': err("Error556","Si fecha HepC=1845, resultado=0")
    if v(42) not in ['0','4','5','21','']: err("Error557","Valores HepC: 0,4,5,21")

    # Var 43-46: Escalas desarrollo
    for vi in [43,44,45,46]:
        if v(vi) in ['3','4','5'] and v(52)<='1900-01-01': err(f"Error{558+(vi-43)*4}",f"Escala V{vi} requiere fecha valoración")
        if v(vi) not in ['0','3','4','5','21','']: err(f"Error{559+(vi-43)*4}",f"Valores escala V{vi}: 0,3,4,5,21")
        if (v(vi) in ['3','4','5','21'] and a>=8) or (v(vi)=='0' and a>=0 and a<8): err(f"Error{560+(vi-43)*4}",f"Escala V{vi}: si edad<8 no puede ser 0, si >=8 no puede ser 3,4,5,21")

    # Var 47: Tratamiento ablativo
    if v(86)=='3' and v(88)=='19' and v(47)=='0': err("Error673","Si inspección visual positiva, registrar tratamiento")
    if v(88)!='19' and v(47)!='0' and v(47)!='': err("Error575","Si resultado tamizaje≠19, tratamiento=0")
    if v(47)!='0' and v(47)!='' and sx!='F': err("Error047","Si tratamiento≠0, sexo debe ser F")
    if v(47) not in ['0','6','7','8','9','10','21','']: err("Error576","Valores tratamiento: 0,6,7,8,9,10,21")

    # Var 48: Oximetría
    if v(48) in ['4','5'] and v(65)<='1900-01-01': err("Error578","Si oximetría=4,5, registrar fecha")
    if v(48) not in ['0','4','5','21','']: err("Error579","Valores oximetría: 0,4,5,21")
    if v(48)=='21' and v(65) not in COM_NO_REALIZ: err("Error581","Si oximetría=21, fecha comodín")

    # Var 49: Fecha parto
    if v(49)!='1845-01-01' and v(49)!='' and sx!='F': err("Error049","Fecha parto requiere sexo F")
    if fv(v(49)) and v(49)>fc: err("Error123","Fecha parto > fecha corte")
    if fv(v(49)) and fv(fn) and v(49)<=fn: err("Error173","Fecha parto <= fecha nacimiento")
    if v(49)!='1845-01-01' and v(49)!='' and a>=0 and (a<10 or a>=60): err("Error294","Fecha parto requiere edad 10-59")
    if v(49)!='1845-01-01' and v(49)!='' and v(50)=='1845-01-01': err("Error296","Si fecha parto≠1845, fecha salida≠1845")

    # Var 50: Fecha salida parto
    if v(50)!='1845-01-01' and v(50)!='' and sx!='F': err("Error050","Fecha salida parto requiere sexo F")
    if fv(v(50)) and v(50)>fc: err("Error124","Fecha salida parto > fecha corte")
    if fv(v(49)) and fv(v(50)) and v(49)>v(50): err("Error300","Fecha parto > fecha salida parto")

    # Var 51: Lactancia
    if v(51)!='1845-01-01' and v(51)!='' and sx=='M' and ms>=7: err("Error051","Lactancia no aplica sexo M >=7 meses")
    if fv(v(51)) and v(51)>fc: err("Error125","Fecha lactancia > fecha corte")
    if v(14)!='1' and ms>=7 and v(51)!='1845-01-01' and v(51)!='': err("Error583","Si no gestante y >=7m, lactancia=1845")

    # Var 52-58: Fechas > corte
    for vi in [52,58]:
        if fv(v(vi)) and v(vi)>fc: err(f"Error{'126' if vi==52 else '130'}",f"Fecha V{vi} > fecha corte")

    # Var 53: Anticoncepción
    if v(53)!='1845-01-01' and v(53)!='' and a>=0 and a<10: err("Error304","Anticoncepción no aplica <10 años")
    if v(53)=='1845-01-01' and a>=10: err("Error305","Si >=10 años, anticoncepción no debe ser 1845")
    if fv(v(53)) and v(53)>fc: err("Error127","Fecha anticoncepción > fecha corte")

    # Var 54,55: Método anticonceptivo
    if v(55)!='1845-01-01' and v(55)!='' and v(54)=='0': err("Error309","Si fecha método≠1845, método≠0")
    if v(55)=='1845-01-01' and v(54)!='0' and v(54)!='': err("Error306","Si fecha método=1845, método=0")
    if fv(v(55)) and v(55)>fc: err("Error128","Fecha método > fecha corte")

    # Var 56: Primera consulta prenatal
    if fv(v(56)) and fv(v(58)) and v(56)>v(58): err("Error318","Fecha primer control > último control prenatal")
    if fv(v(56)) and v(56)>fc: err("Error129","Fecha primer control > fecha corte")

    # Var 57: Glicemia basal
    if fv(v(105)) and (v(57)=='0' or v(57)>='998'): err("Error584","Si fecha glicemia válida, registrar resultado")
    if v(105) in COM_NO_REALIZ and v(57)!='998': err("Error585","Si fecha glicemia comodín, resultado=998")
    if v(57)=='998' and v(105) not in COM_NO_REALIZ: err("Error585","Si resultado glicemia=998, fecha comodín")
    if v(105)=='1845-01-01' and v(57)!='0' and a>=0 and a>=29: err("Error586","Si fecha glicemia=1845 y >=29 años, resultado=0")

    # Var 59,60,61: Suministros prenatales
    for vi in [59,60,61]:
        if v(vi) not in ['0','1','16','17','18','20','21','']: err(f"Error{587+vi-59}",f"Valores V{vi}: 0,1,16,17,18,20,21")

    # Var 62: Fecha agudeza visual
    if fv(v(62)) and v(62)>fc: err("Error131","Fecha agudeza visual > fecha corte")
    if v(27)=='0' and v(28)=='0' and v(62)!='1845-01-01' and v(62)!='': err("Error590","Si agudeza izq=0 y der=0, fecha=1845")

    return e
