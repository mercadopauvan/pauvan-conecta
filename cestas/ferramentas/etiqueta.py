# Etiquetas das cestas natalinas: 1/8 de A4 (105 x 74,25 mm), 8 por folha, espaço branco entre elas para cortar.
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.graphics.barcode import code128
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
import json, sys, os
F='/usr/share/fonts/truetype/dejavu/'
pdfmetrics.registerFont(TTFont('R', F+'DejaVuSans.ttf')); pdfmetrics.registerFont(TTFont('B', F+'DejaVuSans-Bold.ttf'))
W,H=A4; CW,CH=W/2,H/4; GAP=3*mm  # 3 mm de cada lado = 6 mm de branco entre etiquetas
def brl(v): s=f'{v:,.2f}'; return 'R$ '+s.replace(',','X').replace('.',',').replace('X','.')
def cesta_icone(c,x,y,s):  # marcador do desenho do Gemini (no ar entra a imagem gerada)
    c.setFillColorRGB(.55,.35,.18); c.setStrokeColorRGB(.4,.24,.1); c.setLineWidth(.6)
    c.roundRect(x,y,s,s*.55,s*.08,fill=1); c.setFillColorRGB(.85,.15,.15); c.circle(x+s*.3,y+s*.66,s*.13,fill=1,stroke=0)
    c.setFillColorRGB(.15,.5,.2); c.circle(x+s*.62,y+s*.7,s*.15,fill=1,stroke=0); c.setFillColorRGB(.95,.75,.2); c.circle(x+s*.47,y+s*.78,s*.1,fill=1,stroke=0)
    c.setStrokeColorRGB(.4,.24,.1); c.setLineWidth(1.2); c.arc(x+s*.1,y+s*.2,x+s*.9,y+s*1.15,0,180)
def etiqueta(c,x0,y0,ce):
    x,y,w,h=x0+GAP,y0+GAP,CW-2*GAP,CH-2*GAP
    c.setStrokeColorRGB(.8,.8,.8); c.setLineWidth(.4); c.roundRect(x,y,w,h,2.5*mm)
    p=3.5*mm; ic=15*mm
    cesta_icone(c,x+w-p-ic,y+h-p-ic*1.05,ic)
    c.setFillColorRGB(.55,.12,.12); c.setFont('B',12); c.drawString(x+p,y+h-p-11,ce['nome'][:30])
    c.setFillColorRGB(.1,.1,.1)
    its=[f"{i['qtd']}x {i['desc']}" for i in ce['itens']]
    area=(y+h-p-21)-(y+p+18.5*mm)  # espaço entre o nome e o código de barras
    larg=w-2*p-ic-2*mm  # o desenho fica no canto; a lista não passa por baixo dele
    duas=False
    for fs in (8.5,8,7.5,7,6.5,6):
        if len(its)*(fs+1.8)<=area: break
    else:
        duas=True
        for fs in (7,6.5,6,5.5,5):
            if ((len(its)+1)//2)*(fs+1.6)<=area: break
    colw=larg/2 if duas else larg
    c.setFont('R',fs); top=y+h-p-21-fs*.2; n=(len(its)+1)//2 if duas else len(its)
    for k,t in enumerate(its):
        col,lin=(k//n,k%n) if duas else (0,k)
        mx=int(colw/(fs*.55)); c.drawString(x+p+col*colw,top-lin*(fs+(1.6 if duas else 1.8)),t if len(t)<=mx else t[:mx-1]+'…')
    # rodapé: código de barras (SKU) e valor grande
    cod=ce.get('codigo') or cod_barras(ce['sku'])
    bc=code128.Code128(cod,barHeight=13*mm,barWidth=.42*mm,humanReadable=False)
    bx,by=x+p,y+p+3.2*mm; bc.drawOn(c,bx-bc.lquiet,by)
    c.setFont('R',7); c.drawCentredString(bx+bc.width/2-bc.lquiet,y+p,cod)
    c.setFillColorRGB(.12,.36,.18); c.setFont('B',25); c.drawRightString(x+w-p,y+p+4*mm,brl(ce['total']))
    c.setFont('R',6.5); c.setFillColorRGB(.3,.3,.3); c.drawRightString(x+w-p,y+p+13.5*mm,'VALOR DA CESTA')
def cod_barras(sku):
    # código interno do Plenus = SKU + dígito verificador (módulo 10, pesos 3/1 da direita)
    d=[int(x) for x in str(sku)][::-1]
    return f"{sku}{(10-sum(v*(3 if i%2==0 else 1) for i,v in enumerate(d))%10)%10}"
def gerar(cestas,saida):
    c=canvas.Canvas(saida,pagesize=A4); c.setTitle('Etiquetas Cestas Natalinas')
    for k,ce in enumerate(cestas):
        if k and k%8==0: c.showPage()
        i=k%8; etiqueta(c,(i%2)*CW,H-(i//2+1)*CH,ce)
    c.save()
if __name__=='__main__': gerar(json.load(open(sys.argv[1])),sys.argv[2])
