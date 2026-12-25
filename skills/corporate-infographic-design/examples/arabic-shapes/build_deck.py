"""Arabic RTL sample: Style DNA + shape library with Arabic text (orbit with icons, right-to-left road,
right-to-left staircase, bubble stats). Usage: python build_deck.py [seed] [out.pptx]"""
import sys; import os; sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', 'scripts'))
import style_dna as sd, shape_library as sl
from style_dna import W,H
seed = int(sys.argv[1]) if len(sys.argv) > 1 else 24
S=sd.roll_style(seed=seed); prs=sd.new_deck(S)
items=[("٠١","السجل الموحد","سجل واحد لكل مريض"),("٠٢","عيادات تمريضية","يقودها طاقم التمريض"),("٠٣","الاستشارة عن بعد","مركز واحد للمدينة"),("٠٤","صيدلية العيادة","الدواء في نفس الزيارة"),("٠٥","النقل المجتمعي","رحلات مجدولة للمرضى")]
s=sd.blank(prs,S)
sd.label(s,S,W-6-S.margin,0.55,6,"نموذج التشغيل")
sd.title(s,S,"ستة محاور","لوعد واحد للمريض",x=W-5.6-S.margin,y=0.85,w=5.6,hgt=2.0)
sl.orbit_hub(s,S,4.3,4.1,1.8,"وعد المريض",items,label_w=2.0,icons=["database","users","globe","shield","compass"])
s2=sd.blank(prs,S)
sd.title(s2,S,"رحلة المريض","خمس خطوات",x=W-6-S.margin,y=0.75,w=6,hgt=1.8)
sl.winding_road(s2,S,S.margin,2.5,W-2*S.margin,4.2,items,icons=["search","clock","check","link","target"])
s3=sd.blank(prs,S)
sd.title(s3,S,"مراحل النضج","من التجربة إلى التوسع",x=W-7-S.margin,y=0.75,w=7,hgt=1.8)
sl.staircase(s3,S,S.margin,2.6,W-2*S.margin,4.1,items[:4])
s4=sd.blank(prs,S)
sd.title(s4,S,"النتائج","بعد عامين",x=W-6-S.margin,y=0.75,w=6,hgt=1.8)
sl.bubble_cluster(s4,S,S.margin,2.2,8,4.6,[("٣٨٪","زيادة في الرحلات",38),("١٢ د","وقت أقل",24),("٤٫٦","رضا المرضى",18)])
out = sys.argv[2] if len(sys.argv) > 2 else f'arabic_shapes_seed{seed}.pptx'
prs.save(out); print(out)
