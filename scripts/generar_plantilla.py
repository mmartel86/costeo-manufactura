import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
wb=Workbook()
F=lambda **k: Font(**{"name":"Arial","size":10,**k})
BLUE=F(color="0000FF"); BOLD=F(bold=True); GREEN=F(color="008000"); H=F(bold=True,color="FFFFFF")
HF=PatternFill("solid",fgColor="1F3864"); YEL=PatternFill("solid",fgColor="FFFF00")
MX='$#,##0.00;($#,##0.00);-'; PCT='0.0%;(0.0%);-'
thin=Border(bottom=Side(style="thin",color="BBBBBB"))
def sheet(ws,title,headers,widths):
    ws["A1"]=title; ws["A1"].font=F(bold=True,size=13)
    for i,h in enumerate(headers,1):
        c=ws.cell(3,i,h); c.font=H; c.fill=HF; c.alignment=Alignment(wrap_text=True,vertical="center")
    for i,w in enumerate(widths): ws.column_dimensions[chr(65+i)].width=w
    for row in ws.iter_rows():
        for c in row:
            if c.font.name!="Arial": c.font=F()
def inp(c,v,fmt=None,note=None):
    c.value=v; c.font=BLUE
    if fmt: c.number_format=fmt
    if note: c.comment=Comment(note,"Supuesto")

# Leyenda
L=wb.active; L.title="Leyenda"
rows=["Plantilla de análisis de precio unitario (APU) para piezas manufacturadas",
"Estructura: PU = costo directo + indirectos + financiamiento + utilidad (criterio LOPSRM adaptado a manufactura)",
"",
"Cómo usarla:",
"• Texto AZUL = dato de entrada; edítalo. Texto NEGRO = fórmula; no lo toques. VERDE = liga a otra hoja.",
"• Fondo AMARILLO = supuesto clave a revisar en cada cotización.",
"• 1) Captura insumos en 'Materiales'. 2) Ajusta salarios y FSR en 'Mano_de_obra'.",
"  3) Ajusta el costo horario de la máquina en 'Costo_horario_CNC'. 4) Arma la pieza en 'APU'.",
"",
"Ejemplo incluido: spoiler de fibra de carbono con molde de tooling board.",
"TODOS los valores son ilustrativos (no son cotizaciones). Moneda: MXN sin IVA salvo indicación.",
"Autor: Marco Rodríguez · Ensenada, B.C."]
for i,t in enumerate(rows,1): L.cell(i,1,t).font=F(bold=(i in (1,4)))
L.column_dimensions["A"].width=110

# Materiales
M=wb.create_sheet("Materiales")
sheet(M,"Insumos — Materiales",["Clave","Descripción","Unidad","Precio unitario","Fuente / fecha"],[10,42,10,16,34])
mats=[("MAT-01","Tela de carbono twill 200 g/m²","m²",700,"Supuesto ilustrativo"),
("MAT-02","Resina epóxica de laminación","kg",500,"Supuesto ilustrativo"),
("MAT-03","Consumibles de vacío por pieza (bolsa, peel ply, malla, sellador)","pza",250,"Supuesto ilustrativo"),
("MAT-04","Tooling board (bloque para molde)","m³",45000,"Supuesto ilustrativo"),
("MAT-05","Desmoldante y sellador de molde","jgo",350,"Supuesto ilustrativo")]
for r,(a,b,u,p,s) in enumerate(mats,4):
    M.cell(r,1,a); M.cell(r,2,b); M.cell(r,3,u); inp(M.cell(r,4),p,MX); M.cell(r,5,s)

# Mano de obra
W=wb.create_sheet("Mano_de_obra")
sheet(W,"Insumos — Mano de obra (salario real)",["Clave","Categoría","Salario base diario","FSR","Salario real diario","Horas por jornada","Costo por hora"],[10,30,16,10,16,14,14])
mo=[("MO-01","Laminador",450,1.62),("MO-02","Operador CNC",600,1.62),("MO-03","Acabador / pulidor",420,1.62)]
for r,(a,b,s,f) in enumerate(mo,4):
    W.cell(r,1,a); W.cell(r,2,b); inp(W.cell(r,3),s,MX)
    inp(W.cell(r,4),f,"0.0000","FSR ilustrativo: incluye IMSS, INFONAVIT, prestaciones de ley y días no laborados. Calcular según la integración propia.")
    W.cell(r,4).fill=YEL
    W.cell(r,5,f"=C{r}*D{r}").number_format=MX
    inp(W.cell(r,6),8,"0")
    W.cell(r,7,f"=E{r}/F{r}").number_format=MX

# Costo horario
C=wb.create_sheet("Costo_horario_CNC")
sheet(C,"Costo horario — Router CNC 3 ejes",["Concepto","Valor","Unidad / nota"],[40,16,46])
items=[("Valor de adquisición (Va)",450000,"MXN"),("Valor de rescate (% de Va)",0.10,"fracción"),
("Vida económica (Ve)",12000,"horas"),("Tasa de interés anual (i)",0.12,"fracción"),
("Horas trabajadas por año (Hea)",2000,"horas"),("Seguro anual (% de Va)",0.02,"fracción"),
("Factor de mantenimiento (Ko)",0.60,"fracción de la depreciación"),
("Potencia instalada",7.5,"kW"),("Factor de carga",0.6,"fracción"),("Tarifa eléctrica",3.2,"MXN/kWh"),
("Herramienta de corte (desgaste)",25,"MXN/hora")]
for r,(a,v,u) in enumerate(items,4):
    C.cell(r,1,a); inp(C.cell(r,2),v,PCT if u.startswith("fracción") and v<1 and "Ko" not in a else (MX if "MXN" in u else "#,##0.00")); C.cell(r,3,u)
C["B4"].fill=YEL
r=16; C.cell(r-1,1,"Cálculo").font=BOLD
calc=[("Depreciación  D = (Va − Vr) / Ve","=(B4-B4*B5)/B6"),
("Inversión  Im = (Va + Vr) / (2·Hea) · i","=(B4+B4*B5)/(2*B8)*B7"),
("Seguros  Sm = (Va + Vr) / (2·Hea) · s","=(B4+B4*B5)/(2*B8)*B9"),
("Mantenimiento  M = Ko · D","=B10*B16"),
("Energía  = kW · carga · tarifa","=B11*B12*B13"),
("Herramienta de corte","=B14"),
("Operación (operador CNC)","=Mano_de_obra!G5")]
for i,(a,f) in enumerate(calc):
    C.cell(r+i,1,a); c=C.cell(r+i,2,f); c.number_format=MX
    if "Mano_de_obra" in f: c.font=GREEN
C.cell(r+7,1,"Costo horario total").font=BOLD
C.cell(r+7,2,f"=SUM(B{r}:B{r+6})").number_format=MX; C.cell(r+7,2).font=BOLD
CH=f"Costo_horario_CNC!$B${r+7}"

# APU
A=wb.create_sheet("APU")
sheet(A,"Análisis de precio unitario — Spoiler de fibra de carbono (por pieza)",["Clave","Concepto","Unidad","Cantidad","Costo unitario","Importe"],[10,46,8,12,16,16])
def look(sheetn,key,col):
    return f"=INDEX({sheetn}!${col}$4:${col}$60,MATCH(A{{r}},{sheetn}!$A$4:$A$60,0))"
A["H3"]="Supuestos"; A["H3"].font=BOLD
inp(A["I4"],50,"0","Piezas que amortizan el molde"); A["H4"]="Piezas por molde"; A["I4"].fill=YEL
inp(A["I5"],0.0589,"0.0000","Bloque 1280×260×177 mm"); A["H5"]="Volumen tooling board (m³)"
inp(A["I6"],5.5,"0.0","Del CAM: desbaste 54 min + acabado 278 min"); A["H6"]="Horas CNC del molde"
inp(A["I7"],1.3,"0.00"); A["H7"]="Tela neta por pieza (m²)"
inp(A["I8"],0.30,PCT); A["H8"]="Desperdicio de tela"
A.column_dimensions["H"].width=28; A.column_dimensions["I"].width=10
r=4
def sec(t):
    global r; A.cell(r,2,t).font=BOLD; r+=1
def line(key,desc,unit,qty,cost):
    global r
    A.cell(r,1,key); A.cell(r,2,desc); A.cell(r,3,unit)
    q=A.cell(r,4,qty); q.number_format="0.0000"
    if not str(qty).startswith("="): q.font=BLUE
    c=A.cell(r,5,cost.replace("{r}",str(r))); c.number_format=MX; c.font=GREEN
    A.cell(r,6,f"=D{r}*E{r}").number_format=MX; r+=1
sec("Materiales"); s1=r
line("MAT-01","Tela de carbono 200 g/m²","m²","=$I$7*(1+$I$8)",look("Materiales","",'D'))
line("MAT-02","Resina epóxica","kg",0.25,look("Materiales","",'D'))
line("MAT-03","Consumibles de vacío","pza",1,look("Materiales","",'D'))
e1=r-1; A.cell(r,2,"Subtotal materiales"); A.cell(r,6,f"=SUM(F{s1}:F{e1})").number_format=MX; st1=r; r+=2
sec("Mano de obra"); s2=r
line("MO-01","Laminado y bolsa de vacío","h",2.5,look("Mano_de_obra","",'G'))
line("MO-03","Recorte en plantilla y acabado","h",1.5,look("Mano_de_obra","",'G'))
e2=r-1; A.cell(r,2,"Subtotal mano de obra"); A.cell(r,6,f"=SUM(F{s2}:F{e2})").number_format=MX; st2=r; r+=1
A.cell(r,2,"Herramienta menor (% de mano de obra)"); inp(A.cell(r,4),0.03,PCT); A.cell(r,6,f"=D{r}*F{st2}").number_format=MX; hm=r; r+=2
sec("Molde amortizado (maquinaria y equipo)"); s3=r
A.cell(r,1,"MAT-04"); A.cell(r,2,"Tooling board"); A.cell(r,3,"m³"); A.cell(r,4,"=$I$5/$I$4").number_format="0.000000"
A.cell(r,5,f"=INDEX(Materiales!$D$4:$D$60,MATCH(A{r},Materiales!$A$4:$A$60,0))").number_format=MX; A.cell(r,5).font=GREEN; A.cell(r,6,f"=D{r}*E{r}").number_format=MX; r+=1
A.cell(r,1,"CH-01"); A.cell(r,2,"Maquinado CNC del molde"); A.cell(r,3,"h"); A.cell(r,4,"=$I$6/$I$4").number_format="0.0000"
A.cell(r,5,"="+CH).number_format=MX; A.cell(r,5).font=GREEN; A.cell(r,6,f"=D{r}*E{r}").number_format=MX; r+=1
A.cell(r,1,"MAT-05"); A.cell(r,2,"Desmoldante y sellado del molde"); A.cell(r,3,"jgo"); A.cell(r,4,"=1/$I$4").number_format="0.0000"
A.cell(r,5,f"=INDEX(Materiales!$D$4:$D$60,MATCH(A{r},Materiales!$A$4:$A$60,0))").number_format=MX; A.cell(r,5).font=GREEN; A.cell(r,6,f"=D{r}*E{r}").number_format=MX; r+=1
e3=r-1; A.cell(r,2,"Subtotal molde"); A.cell(r,6,f"=SUM(F{s3}:F{e3})").number_format=MX; st3=r; r+=2
A.cell(r,2,"COSTO DIRECTO").font=BOLD; A.cell(r,6,f"=F{st1}+F{st2}+F{hm}+F{st3}").number_format=MX; A.cell(r,6).font=BOLD; cd=r; r+=1
for name,val,note in [("Indirectos",0.15,"Oficina y planta"),("Financiamiento",0.02,"Flujo de anticipos y cobro"),("Utilidad",0.15,None)]:
    A.cell(r,2,f"{name} (% sobre acumulado)"); inp(A.cell(r,4),val,PCT,note); A.cell(r,4).fill=YEL
    A.cell(r,6,f"=D{r}*SUM(F${cd}:F{r-1})").number_format=MX; r+=1
A.cell(r,2,"PRECIO UNITARIO (sin IVA)").font=BOLD; A.cell(r,6,f"=SUM(F{cd}:F{r-1})").number_format=MX; A.cell(r,6).font=BOLD
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if c.font.name!="Arial":
                c.font=Font(name="Arial",size=10,bold=c.font.bold,color=c.font.color)
wb.calculation.fullCalcOnLoad=True
wb.save(sys.argv[1])
