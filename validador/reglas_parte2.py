"""Reglas Variables 63-118 del Excel Controles RPED"""
from reglas_parte1 import COM_NO_REALIZ, COM_VALIDOS, fv, tf

def reglas_parte2(campos, nl, fc, id_pac=''):
    e=[]
    def err(c,m): e.append(f"Línea {nl}|{c}|{id_pac}|{m}")
    def v(i): return campos[i].strip() if i<len(campos) else ""
    from reglas_parte1 import calcular_edad
    ed=calcular_edad(v(9),fc); a=ed[0] if ed else -1; ms=ed[1] if ed else -1
    sx=v(10).upper(); fn=v(9)

    # Fechas > corte (bloque masivo)
    fvc={63:"tamizaje VALE",64:"tacto rectal",65:"oximetría",66:"colonoscopia",
         67:"sangre oculta",69:"tamizaje auditivo",72:"toma LDL",73:"toma PSA",
         75:"tamizaje visual",76:"salud bucal",78:"antígeno HepB",80:"tamizaje sífilis",
         82:"prueba VIH",84:"TSH neonatal",87:"tamizaje cuello uterino",91:"colposcopia",
         93:"biopsia cérvix",96:"mamografía",99:"biopsia mama",100:"resultado biopsia mama",
         103:"hemoglobina",105:"glicemia basal",106:"creatinina",110:"tamizaje HepC",
         111:"toma HDL",112:"baciloscopia",118:"triglicéridos"}
    for idx,nm in fvc.items():
        if fv(v(idx)) and v(idx)>fc: err(f"Error-FC-V{idx}",f"Fecha {nm} > fecha corte")

    # Fechas < fecha nacimiento
    for idx in [63,64,65,66,67,69,72,73,75,76,78,80,82,84,87,91,93,96,99,100,103,105,106,110,111,112,118]:
        if fv(v(idx)) and fv(fn) and v(idx)<=fn: err(f"Error-FN-V{idx}",f"Fecha V{idx} <= fecha nacimiento")

    # Var 68,108: Solo 1845-01-01
    if v(68)!='' and v(68)!='1845-01-01': err("Error591","Consulta Psicología debe ser 1845-01-01")
    if v(108)!='' and v(108)!='1845-01-01': err("Error647","Fecha Hb Glicosilada debe ser 1845-01-01")

    # Var 70: Fortificación casera 6-27 meses
    if v(70) in ['1','16','17','18','20','21'] and ms>=0 and (ms<6 or ms>27): err("Error063","Fortificación aplica 6-27 meses")
    if v(70) not in ['0','1','16','17','18','20','21','']: err("Error592","Valores fortificación: 0,1,16,17,18,20,21")
    if v(70)=='0' and ms>=6 and ms<=27: err("Error328","Si edad 6-27 meses, fortificación≠0")

    # Var 71: Vitamina A 24-63 meses
    if v(71) in ['1','16','17','18','20','21'] and ms>=0 and (ms<24 or ms>63): err("Error064","Vitamina A aplica 24-63 meses")
    if v(71) not in ['0','1','16','17','18','20','21','']: err("Error593","Valores vitamina A: 0,1,16,17,18,20,21")
    if v(71)=='0' and ms>=24 and ms<=63: err("Error329","Si edad 24-63 meses, vitamina A≠0")

    # Var 76: Salud bucal / COP
    if v(102)=='0' and v(76)!='1845-01-01' and v(76)!='': err("Error597","Si COP=0, fecha salud bucal=1845")
    if v(102)!='0' and v(102)!='' and v(76)=='1845-01-01': err("Error597","Si COP≠0, fecha salud bucal≠1845")

    # Var 77: Hierro 24-63 meses
    if v(77)!='0' and v(77)!='' and ms>=0 and (ms<24 or ms>63): err("Error669","Hierro aplica 24-63 meses")
    if v(77) not in ['0','1','16','17','18','20','21','']: err("Error598","Valores hierro: 0,1,16,17,18,20,21")
    if v(77)=='0' and ms>=24 and ms<=63: err("Error670","Si edad 24-63 meses, hierro≠0")

    # Var 79: Resultado Hep B
    if fv(v(78)) and v(79) in ['0','21']: err("Error341","Si fecha HepB válida, registrar resultado")
    if v(78) in COM_NO_REALIZ and v(79)!='21': err("Error599","Si fecha HepB comodín, resultado=21")
    if v(79)=='0' and v(78)!='1845-01-01' and v(78)!='': err("Error600","Si resultado HepB=0, fecha=1845")
    if v(79) not in ['0','4','5','21','']: err("Error601","Valores HepB: 0,4,5,21")

    # Var 81: Resultado sífilis
    if fv(v(80)) and v(81) in ['0','21']: err("Error344","Si fecha sífilis válida, registrar resultado")
    if v(80) in COM_NO_REALIZ and v(81)!='21': err("Error602","Si fecha sífilis comodín, resultado=21")
    if v(81)=='0' and v(80)!='1845-01-01' and v(80)!='': err("Error603","Si resultado sífilis=0, fecha=1845")
    if v(81) not in ['0','4','5','21','']: err("Error604","Valores sífilis: 0,4,5,21")

    # Var 83: Resultado VIH
    if fv(v(82)) and v(83) in ['0','21']: err("Error346","Si fecha VIH válida, registrar resultado")
    if v(82) in COM_NO_REALIZ and v(83)!='21': err("Error605","Si fecha VIH comodín, resultado=21")
    if v(82)=='1845-01-01' and v(83)!='0': err("Error606","Si fecha VIH=1845, resultado=0")
    if v(83) not in ['0','4','5','21','']: err("Error607","Valores VIH: 0,4,5,21")

    # Var 84/85: TSH neonatal
    if v(85)=='0' and v(84)!='1845-01-01' and v(84)!='': err("Error350","Si TSH=0, fecha=1845")
    if v(85) not in ['0','4','5','21','']: err("Error608","Valores TSH: 0,4,5,21")
    if v(85)=='21' and v(84) not in COM_NO_REALIZ: err("Error609","Si TSH=21, fecha comodín")

    # Var 86: Tamizaje cuello uterino
    if v(86)!='0' and v(86)!='' and (sx!='F' or (a>=0 and a<10)): err("Error069","Tamizaje cuello uterino requiere sexo F >=10 años")
    if v(86) in ['1','2','3','4'] and v(87)<='1900-01-01': err("Error610","Si tamizaje=1-4, registrar fecha")
    if v(86) in ['1','4']:
        try:
            r88=int(v(88))
            if r88<1 or r88>18: err("Error611","Si tamizaje=1,4 resultado citología debe ser 1-18")
        except: pass
    if v(86) in ['2','3'] and v(88) not in ['19','20']: err("Error612","Si tamizaje=2,3 resultado debe ser 19,20")
    if v(86)=='0' and (v(87)!='1845-01-01' or v(88)!='0'): err("Error613","Si tamizaje=0, fecha=1845 y resultado=0")
    if v(86)=='21' and (v(87) not in COM_NO_REALIZ or v(88)!='21'): err("Error614","Si tamizaje=21, fecha comodín y resultado=21")

    # Var 87: Fecha tamizaje cuello uterino
    if fv(v(87)):
        try:
            r=int(v(88))
            if r<1 or r>20: err("Error352","Si fecha tamizaje válida, resultado 1-20")
        except: err("Error352","Si fecha tamizaje válida, resultado 1-20")
    if v(87)!='1845-01-01' and v(87)!='' and sx!='F': err("Error071","Fecha tamizaje cuello requiere sexo F")
    if v(87)!='1845-01-01' and v(87)!='' and a>=0 and a<10: err("Error070","Fecha tamizaje cuello requiere >=10 años")

    # Var 88: Resultado cuello uterino
    if v(88)!='0' and v(88)!='' and a>=0 and a<10: err("Error072","Resultado cuello uterino requiere >=10 años")
    if v(88)!='0' and v(88)!='' and sx!='F': err("Error073","Resultado cuello uterino requiere sexo F")

    # Var 89: Calidad muestra citología
    if v(89) in ['1','2','3']:
        try:
            r=int(v(88))
            if r<1 or r>18: err("Error354","Si calidad muestra 1-3, resultado citología 1-18")
        except: err("Error354","Si calidad muestra, resultado citología requerido")
    if v(89)=='4' and v(88)!='18': err("Error615","Si calidad=4(rechazada), resultado=18(inadecuada)")
    if v(89) in ['1','2','3','4','999'] and a>=0 and a<10: err("Error074","Calidad muestra requiere >=10 años")
    if v(89)!='0' and v(89)!='' and sx!='F': err("Error075","Calidad muestra requiere sexo F")

    # Var 90: IPS tamizaje
    if v(90)!='0' and v(90)!='' and a>=0 and a<10: err("Error076","IPS tamizaje requiere >=10 años")
    if v(90)!='0' and v(90)!='' and sx!='F': err("Error077","IPS tamizaje requiere sexo F")
    if v(89) in ['1','2','3','4'] and v(90) in ['0','999']: err("Error355","Si calidad muestra, IPS≠0,999")

    # Var 91: Colposcopia
    if v(91)!='1845-01-01' and v(91)!='' and a>=0 and a<10: err("Error078","Colposcopia requiere >=10 años")
    if v(91)!='1845-01-01' and v(91)!='' and sx!='F': err("Error079","Colposcopia requiere sexo F")

    # Var 92: Resultado LDL
    if fv(v(72)) and (v(92)=='0' or v(92)>='998'): err("Error617","Si fecha LDL válida, registrar resultado")
    if v(72) in COM_NO_REALIZ and v(92)!='998': err("Error618","Si fecha LDL comodín, resultado=998")
    if v(92)=='998' and v(72) not in COM_NO_REALIZ: err("Error618","Si resultado LDL=998, fecha comodín")
    if v(72)=='1845-01-01' and v(92)!='0' and v(92)!='' and a>=29: err("Error619","Si fecha LDL=1845 y >=29, resultado=0")

    # Var 93: Biopsia cérvix
    if v(93)!='1845-01-01' and v(93)!='' and sx!='F': err("Error083","Biopsia cérvix requiere sexo F")
    if v(93)!='1845-01-01' and v(93)!='' and a>=0 and a<10: err("Error082","Biopsia cérvix requiere >=10 años")

    # Var 94: Resultado biopsia cérvix
    if v(94) in ['1','3','4','5','6'] and v(93)<='1900-01-01': err("Error359","Si resultado biopsia, registrar fecha")
    if v(94) not in ['0','1','3','4','5','6','21','']: err("Error620","Valores biopsia cérvix: 0,1,3,4,5,6,21")
    if v(94)=='0' and v(93)!='1845-01-01' and v(93)!='': err("Error621","Si resultado=0, fecha=1845")
    if v(94)=='21' and v(93) not in COM_NO_REALIZ: err("Error622","Si resultado=21, fecha comodín")
    if v(94) in ['1','3','4','5','6','21'] and a>=0 and a<=10: err("Error084","Resultado biopsia requiere >10 años")
    if v(94)!='0' and v(94)!='' and sx!='F': err("Error085","Resultado biopsia requiere sexo F")

    # Var 95: Resultado HDL
    if fv(v(111)) and (v(95)=='0' or v(95)>='998'): err("Error623","Si fecha HDL válida, registrar resultado")
    if v(111) in COM_NO_REALIZ and v(95)!='998': err("Error624","Si fecha HDL comodín, resultado=998")
    if v(95)=='998' and v(111) not in COM_NO_REALIZ: err("Error624","Si resultado HDL=998, fecha comodín")
    if v(111)=='1845-01-01' and v(95)!='0' and v(95)!='' and a>=29: err("Error625","Si fecha HDL=1845 y >=29, resultado=0")

    # Var 96: Mamografía
    if v(96)!='1845-01-01' and v(96)!='' and a>=0 and a<35: err("Error088","Mamografía requiere >=35 años")
    if v(96)!='1845-01-01' and v(96)!='' and sx!='F': err("Error089","Mamografía requiere sexo F")
    if sx=='F' and v(96)=='1845-01-01' and a>=50: err("Error362","Mujer >=50, mamografía no puede ser 1845")

    # Var 97: Resultado mamografía
    if a>=50 and sx=='F' and v(96) in COM_NO_REALIZ and v(97)!='21': err("Error626","Mujer>=50 con comodín mamografía, resultado=21")
    if fv(v(96)) and v(97) not in ['1','2','3','4','5','6','7']: err("Error361","Si fecha mamografía válida, resultado BIRADS 1-7")
    if v(96)=='1845-01-01' and v(97)!='0' and v(97)!='': err("Error627","Si fecha mamografía=1845, resultado=0")
    if v(97)!='0' and v(97)!='' and a>=0 and a<35: err("Error090","Resultado mamografía requiere >=35 años")
    if v(97)!='0' and v(97)!='' and sx!='F': err("Error091","Resultado mamografía requiere sexo F")
    if v(97) not in ['0','1','2','3','4','5','6','7','21','']: err("Error628","Valores mamografía: 0,1-7,21")

    # Var 98: Triglicéridos
    if fv(v(118)) and (v(98)=='0' or v(98)>='998'): err("Error629","Si fecha triglicéridos válida, registrar resultado")
    if v(118) in COM_NO_REALIZ and v(98)!='998': err("Error630","Si fecha triglicéridos comodín, resultado=998")
    if v(98)=='998' and v(118) not in COM_NO_REALIZ: err("Error630","Si resultado triglicéridos=998, fecha comodín")
    if v(118)=='1845-01-01' and v(98)!='0' and v(98)!='' and a>=29: err("Error631","Si fecha trig=1845 y >=29, resultado=0")

    # Var 99: Biopsia mama
    if fv(v(99)) and sx!='F': err("Error094","Biopsia mama requiere sexo F")

    # Var 100: Resultado biopsia mama
    if fv(v(99)) and fv(v(100)) and v(100)<v(99): err("Error368","Fecha resultado biopsia < fecha toma")
    if fv(v(100)) and sx!='F': err("Error095","Resultado biopsia mama requiere sexo F")
    if v(101) in ['1','2','3','4','5'] and not fv(v(100)): err("Error369","Si resultado biopsia mama, fecha>1900")

    # Var 101: Resultado biopsia mama
    if (v(100)=='1800-01-01' or fv(v(100))) and v(101)=='0': err("Error367","Si fecha resultado biopsia, resultado≠0")
    if v(101) not in ['0','1','2','3','4','5','21','']: err("Error633","Valores biopsia mama: 0,1,2,3,4,5,21")
    if v(101) in ['1','2','3','4','5','21'] and sx!='F': err("Error096","Resultado biopsia mama requiere sexo F")

    # Var 102: COP
    if ms>=6 and v(76) in COM_NO_REALIZ and v(102)!='21': err("Error634","Si >=6m y salud bucal comodín, COP=21")

    # Var 103: Hemoglobina - mujeres 10-17
    if sx=='F' and a>=10 and a<=17 and v(103)=='1845-01-01': err("Error638","Mujer 10-17, hemoglobina no puede ser 1845")

    # Var 104: Resultado hemoglobina
    h=tf(v(104))
    if h is not None and h!=0 and h!=998:
        if (h>0 and h<1.5) or (h>25 and h<998): err("Warning098","Hemoglobina fuera de rango 1.5-25")
    if fv(v(103)) and (v(104)=='0' or v(104)>='99'): err("Error639","Si fecha hemoglobina válida, registrar resultado")
    if v(103) in COM_NO_REALIZ and sx=='F' and a>=10 and a<=17 and v(104)!='998': err("Error640","Mujer 10-17 con fecha comodín, resultado=998")
    if v(103)=='1845-01-01' and v(104)!='0' and v(104)!='': err("Error641","Si fecha hemoglobina=1845, resultado=0")

    # Var 107: Creatinina
    cr=tf(v(107))
    if cr is not None and cr!=0 and cr!=998 and (cr<0.15 or cr>37): err("Warning099","Creatinina fuera de rango 0.15-37")
    if fv(v(106)) and (v(107)=='0' or v(107)>='998'): err("Error371","Si fecha creatinina válida, registrar resultado")
    if v(106) in COM_NO_REALIZ and v(107)!='998': err("Error645","Si fecha creatinina comodín, resultado=998")
    if v(107)=='998' and v(106) not in COM_NO_REALIZ: err("Error645","Si resultado creatinina=998, fecha comodín")
    if v(106)=='1845-01-01' and v(107)!='0' and v(107)!='' and a>=29: err("Error646","Si fecha creat=1845 y >=29, resultado=0")

    # Var 109: PSA
    if fv(v(73)) and (v(109)=='0' or v(109)>='998' or a<40 or sx!='M'): err("Error649","Si fecha PSA válida, hombre>=40 con resultado")
    if v(109)=='998' and v(73) not in COM_NO_REALIZ: err("Error650","Si PSA=998, fecha comodín")
    if sx=='F' and (v(109)!='0' or v(73)!='1845-01-01'): err("Error651","Sexo F: PSA=0 y fecha=1845")
    if a>=0 and a<40 and sx=='M' and (v(109)!='0' or v(73)!='1845-01-01'): err("Error652","Hombre<40: PSA=0 y fecha=1845")

    # Var 113: Baciloscopia
    if fv(v(112)) and v(113) not in ['1','2','3']: err("Error375","Si fecha baciloscopia válida, resultado 1,2,3")
    if v(113) not in ['1','2','3','4','21','']: err("Error653","Valores baciloscopia: 1,2,3,4,21")

    # Var 114: Riesgo cardiovascular
    if v(114) in ['4','5','6','21'] and a>=0 and a<18: err("Warning654","Riesgo cardiovascular aplica >=18 años")
    if v(114) not in ['0','4','5','6','21','']: err("Error655","Valores riesgo CV: 0,4,5,6,21")

    # Var 117: Riesgo metabólico
    if v(117) in ['4','5','6','21'] and a>=0 and a<18: err("Warning664","Riesgo metabólico aplica >=18 años")
    if v(117) not in ['0','4','5','6','21','']: err("Error665","Valores riesgo metab: 0,4,5,6,21")

    return e
