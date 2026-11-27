"""Run the bundled DOCX renderer using the PDF exported by native Word on Windows.

The runtime has no LibreOffice on this host. Only the conversion function is
replaced; the bundled renderer still performs rasterization and page naming.
"""
import importlib.util, sys, json
from pathlib import Path
from pypdf import PdfReader
from PIL import Image, ImageOps, ImageDraw
ROOT=Path(__file__).resolve().parents[1]
STEM='信用卡代收平台功能範圍暨驗收簽署書_v1.0_2026-11-26'
DOCX=ROOT/'output/docx'/f'{STEM}.docx'
PDF=ROOT/'output/pdf'/f'{STEM}.pdf'
OUT=ROOT/'tmp/signoff-document/render'
assert PDF.stat().st_mtime>=DOCX.stat().st_mtime, 'Re-export PDF after changing DOCX.'
renderer=Path('C:/Users/xd112/.codex/plugins/cache/openai-primary-runtime/documents/26.1119.11507/skills/documents/render_docx.py')
spec=importlib.util.spec_from_file_location('signoff_bundled_renderer',renderer)
mod=importlib.util.module_from_spec(spec);spec.loader.exec_module(mod)
def word_pdf(doc_path,user_profile,convert_tmp_dir,stem,verbose):
 assert Path(doc_path).resolve()==DOCX.resolve()
 return str(PDF),'Converted from the same DOCX using native Word ExportAsFixedFormat.'
mod.convert_to_pdf=word_pdf
sys.argv=[str(renderer),str(DOCX),'--output_dir',str(OUT),'--dpi','135']
mod.main()
r=PdfReader(PDF)
for i,page in enumerate(r.pages,1):
 text=page.extract_text()
 assert len(text)>250,(i,'near-empty page')
 print(json.dumps({'page':i,'characters':len(text)},ensure_ascii=True))
thumbs=[]
for i in range(1,len(r.pages)+1):
 im=Image.open(OUT/f'page-{i}.png').convert('RGB')
 im.thumbnail((330,435))
 tile=Image.new('RGB',(350,470),'#DCE1E5');tile.paste(im,((350-im.width)//2,20))
 ImageDraw.Draw(tile).text((12,450),f'PAGE {i}',fill='black');thumbs.append(tile)
for block in range((len(thumbs)+5)//6):
 sheet=Image.new('RGB',(1050,940),'white')
 for j,t in enumerate(thumbs[block*6:(block+1)*6]):sheet.paste(t,((j%3)*350,(j//3)*470))
 sheet.save(OUT/f'contact-{block+1}.png')
print('Rendered and produced QA contact sheets.')
