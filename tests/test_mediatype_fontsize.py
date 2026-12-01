# 用法：python3 tests/test_mediatype_fontsize.py convert_epub.py <正文無副檔名、寫死 px 字級的 EPUB>
# 測試用書（《我住长江尾》）有版權，不放進 repo。
import sys, zipfile, re, os, importlib.util
spec=importlib.util.spec_from_file_location('ce', sys.argv[1]); ce=importlib.util.module_from_spec(spec); spec.loader.exec_module(ce)
fails=[]
def ok(c,msg):
    print(('PASS ' if c else 'FAIL ')+msg); c or fails.append(msg)
f=ce.fix_inline_px_font_size
t,n=f('<p><span style="font-size:16px;font-family:x">a</span></p>'); ok('font-size:1em;' in t and n==1,'16px->1em')
t,n=f('<p style="font-size:22px"><span style="font-size:16px">a</span></p><p><span style="font-size:19px">b</span></p>')
ok('font-size:1.375em' in t and 'font-size:0.7273em' in t and 'font-size:1.1875em' in t,'nesting relative to ancestor')
t,n=f('<p style="font-size:1.2em"><span style="font-size:16px">a</span></p>'); ok('16px' in t and n==0,'unknown parent keeps px')
t,n=f('<p><br/><img src="a.jpg"/><span style="font-size:32px">a</span></p>'); ok('font-size:2em' in t,'void/self-closing tags')
t,n=f("<p><span style='font-size: 16px !important'>a</span></p>"); ok('1em !important' in t,'single quote + important')
t,n=f('<p title="a>b"><span style="font-size:8px">x</span></p>'); ok('0.5em' in t,'> inside attribute')
# full book
src=sys.argv[2]; out='/tmp/t/out.epub'
if os.path.exists(out): os.remove(out)
r=ce.convert_epub(src,out); print(r); ok(r['status']=='ok','book converts ok')
z=zipfile.ZipFile(out); body=z.read('OEBPS/Text/par1_1_1').decode()
ok('龍年' in body and '龙年' not in body,'extensionless body converted to traditional')
ok('px' not in ''.join(re.findall(r'font-size:[^;"]+',body)),'no px font-size left in body')
ok(z.namelist()[0]=='mimetype','mimetype first')
imgs=[n for n in z.namelist() if n.endswith('.jpg')]; zs=zipfile.ZipFile(src)
ok(all(z.read(n)==zs.read(n) for n in imgs),'images byte-identical')
sys.exit(1 if fails else 0)
