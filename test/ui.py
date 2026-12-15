# Görev bölmesini sahte Office/Word nesneleriyle tarayıcıda dener.
import asyncio, base64, json, sys
from playwright.async_api import async_playwright
ole = base64.b64encode(open('test/samples/oleObject1.bin','rb').read()).decode()
OOXML = f'<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"><pkg:part pkg:name="/word/document.xml"><pkg:xmlData><w:document xmlns:w="x"><v:shape xmlns:v="z" style="width:92.95pt;height:37.05pt"/><o:OLEObject xmlns:o="y" ProgID="Equation.DSMT4"/></w:document></pkg:xmlData></pkg:part><pkg:part pkg:name="/word/embeddings/oleObject1.bin" pkg:contentType="application/vnd.openxmlformats-officedocument.oleObject"><pkg:binaryData>{ole}</pkg:binaryData></pkg:part></pkg:package>'
MOCK = r"""
window.__ooxml=[]; window.__selOle=false;
window.Office={CoercionType:{Ooxml:'ooxml'},AsyncResultStatus:{Succeeded:'succeeded'},HostType:{Word:'Word'},EventType:{DocumentSelectionChanged:'sel'},
 onReady:(cb)=>setTimeout(()=>cb({host:'Word'}),0),
 context:{requirements:{isSetSupported:()=>true},document:{getSelectedDataAsync:(t,cb)=>cb({status:'succeeded',value:OOXML}),addHandlerAsync:(t,h)=>{window.__selHandler=h}}}};
const rng=()=>({load(){},isEmpty:false,text:'',font:{load(){},size:12},paragraphs:{getFirst:()=>({load(){},text:'',insertParagraph:()=>({getRange:()=>rng()})})},
  inlinePictures:{load(){},items:[]},
  getOoxml:()=>{throw Object.assign(new Error('GeneralException'),{code:'GeneralException'})},
  insertOoxml:(x)=>{window.__ooxml.push(x); return {getRange:()=>({select(){}})}} });
window.Word={run:async(a,b)=>(typeof a==='function'?a:b)({sync:async()=>{},trackedObjects:{add(){},remove(){}},document:{getSelection:()=>rng()}})};
""".replace('OOXML', json.dumps(OOXML))
async def main():
    async with async_playwright() as p:
        b=await p.chromium.launch(); pg=await b.new_page(viewport={'width':340,'height':760})
        logs=[]; pg.on('console',lambda m: logs.append(m.type+': '+m.text)); pg.on('pageerror',lambda e: logs.append('ERR '+str(e)))
        await pg.route('**/office.js', lambda r: r.fulfill(body=MOCK, content_type='application/javascript'))
        await pg.goto('http://localhost:8765/taskpane.html'); await pg.wait_for_timeout(1500)
        # MathType nesnesine tıklanmış gibi
        await pg.evaluate('window.__selOle=true; window.__selHandler()'); await pg.wait_for_timeout(800)
        print('badge:', await pg.inner_text('#editBadge'), '| hidden:', await pg.eval_on_selector('#editBadge','e=>e.hidden'))
        print('field:', await pg.eval_on_selector('#mf','e=>e.getValue("latex-unstyled")'))
        print('button:', await pg.inner_text('#insertBtn'))
        # seçim başka yere geçse de düzenleme açık kalmalı
        await pg.evaluate('window.__selOle=false; window.__selHandler()'); await pg.wait_for_timeout(600)
        print('after deselect hidden:', await pg.eval_on_selector('#editBadge','e=>e.hidden'), '| field:', await pg.eval_on_selector('#mf','e=>e.getValue("latex-unstyled")')[:20] if False else await pg.eval_on_selector('#mf','e=>e.getValue("latex-unstyled").slice(0,20)'))
        await pg.screenshot(path='test/out/edit.png')
        await pg.click('#insertBtn'); await pg.wait_for_timeout(2500)
        print('status:', await pg.inner_text('#status'))
        x = await pg.evaluate('window.__ooxml[0]||""')
        open('test/out/pkg.xml','w').write(x); print('pkg bytes', len(x))
        print('\n'.join(l for l in logs if 'ERR' in l or 'error' in l.lower())[:2000])
        await b.close()
asyncio.run(main())
