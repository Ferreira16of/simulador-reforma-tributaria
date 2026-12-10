import json,openpyxl
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
from openpyxl.utils import get_column_letter as L
raw=json.load(open('raw.json'))
CO=[('graos','Grãos do Piauí'),('mobi','CS Mobi Cuiabá'),('leste','Bloco Leste'),('mercosul','Rodovias Mercosul'),('norte','Escolas Norte'),('sul','Escolas Sul'),('mcp01','MCP01'),('welfare','Welfare Ambiental'),('rota','Rota da Integração'),('lote6','Lote 6')]
ALIAS={'Receita com Construção':'Receita de Construção','Receita Bruta + ativo finan':'Receita Bruta','Receita Bruta Serviços':'Receita Bruta',
 'Remuneração do ativo financeiro':'Remuneração do Ativo Financeiro','Naming Right - 03 Terminais':'Naming Rights',
 'Contingência':'Contingências','Contingências + Deduções de taxas':'Contingências','Deduções':'Deduções / Impostos (total)',
 'Impostos':'Deduções / Impostos (total)','(-) Impostos':'Deduções / Impostos (total)','(-)Deduções':'Deduções / Impostos (total)','Receita Liquida':'Receita Líquida'}
# (rótulo canônico, nível, negrito)
ORD=[('Receita de Construção',0,1),('Receita Bruta com Construção completa',0,0),('Receita Bruta',0,1),
 ('Contraprestação Contratual',1,0),('Desconto IFRS 09',1,0),('Contraprestação Pecuniária',1,0),('Contraprestação OPEX',1,0),('Contraprestação CAPEX',1,0),
 ('Receita Contraprestação',1,0),('Transcerrados - CP Proteção',2,0),('Transcerrados - CP Fixa',2,0),('Aditivo - CP Fixa',2,0),
 ('Receita Tarifária',1,0),('Transcerrados',2,0),('Aditivo',2,0),
 ('Receita Tarifária Argentina Veículos Leves',1,0),('Receita Tarifária Argentina Veículos Pesados',1,0),('Serviços do CUF Argentina',1,0),('Receita Acessoria Argentina',1,0),
 ('Receita Tarifária Brasil Veículos Leves',1,0),('Receita Tarifária Brasil Veículos Pesados',1,0),('Serviços do CUF Brasil',1,0),('Receita Acessoria Brasil',1,0),
 ('Receita de recomposição',1,0),('Receita Reequilíbrio',1,0),('(-) Obrigações Edital',1,0),
 ('Receita Acessória',1,0),('Rec. Acessórias - Locação',1,0),
 ('Locação Espaço p/ Construção ABL AE Carvalho',1,0),('Locação Espaço p/ Construção Shopping Sacomã',1,0),('Locação Espaço p/ Construção ABL Sapopemba',1,0),('Locação Espaço p/ Construção Shopping Cidade Tiradentes',1,0),
 ('ABL Interna - Todos Terminais',1,0),('Publicidade - Todos Terminais',1,0),('Rec. Acessórias - Publicidade - Outdoor',1,0),('Rec. Acessórias - Publicidade - Mercado',1,0),
 ('Naming Rights',1,0),('Compartilhamento de Excedente',1,0),('Compartilhamento de Receita Acessória',1,0),
 ('Receita Financeira IFRS 09',1,0),('Remuneração do Ativo Financeiro',1,0),('Receita de Operação - Contábil',1,0),('Receita Financeira (IFRIC 12)',1,0),
 ('Receita de Construção Ativo Financeiro',1,0),('Receita de Construção Intangível',1,0),('Receita de Ativo Intangível',1,0),
 ('Varzea Grande',1,0),('Nobres',1,0),('Nossa senhora do livramento',1,0),('Jangada',1,0),('Acorizal',1,0),('Rosário do Oeste',1,0),('Barra do Bugres',1,0),('Porto Estrela',1,0),('Cuiabá',1,0),('Privado',1,0),('Lodo',1,0),('Campo Verde',1,0),('Nova Mutum',1,0),('DAE Varzea Grande',1,0),('Chapada de Guimarães',1,0),
 ('Contingências',1,0),
 ('Deduções / Impostos (total)',0,1),('IIBB',1,0),('PIS/COFINS',1,0),('ISS',1,0),('CBS',1,0),('IBS',1,0),('Crédito PIS/COFINS',0,0),
 ('Receita Líquida',0,1)]
idx={c:i for i,(c,_,_) in enumerate(ORD)}
vals={}  # (canon,key)->v
for k,rows in raw.items():
    for lab,v in rows:
        c=ALIAS.get(lab,lab)
        if c not in idx: raise SystemExit(f'sem mapa: {k} {lab}')
        if (c,k) in vals: raise SystemExit(f'duplicado {k} {c}')
        vals[(c,k)]=v
used=[(c,l,b) for c,l,b in ORD if any((c,k) in vals for k,_ in CO)]
