import asyncio, json
from playwright.async_api import async_playwright
MOCK = r"""
window.__ooxml=[]; window.__store={};
const ok=(v)=>({status:'succeeded',value:v});
window.Office={AsyncResultStatus:{Succeeded:'succeeded'},HostType:{Word:'Word'},EventType:{DocumentSelectionChanged:'sel'},
 onReady:(cb)=>setTimeout(()=>cb({host:'Word'}),0),
 context:{requirements:{isSetSupported:()=>true},document:{addHandlerAsync:()=>{},customXmlParts:{
   getByNamespaceAsync:(ns,cb)=>cb(ok(window.__part?[window.__part]:[])),
   addAsync:(xml,cb)=>{const p={xml,getXmlAsync:(c)=>c(ok(p.xml)),deleteAsync:(c)=>{if(window.__part===p)window.__part=null;c(ok())}}; const old=window.__part; window.__part=p; p._old=old; cb(ok(p));}}}}};
// delete of old must not remove new
const rng=()=>({paragraphs:{getFirst:()=>({load(){},text:'',insertParagraph:()=>({getRange:()=>rng()})})},insertOoxml:(x)=>window.__ooxml.push(x),select(){} });
window.Word={run:async(f)=>f({sync:async()=>{},document:{getSelection:()=>({...rng(),parentContentControlOrNullObject:{load(){},isNullObject:true}}),contentControls:{getByTag:()=>({getFirstOrNullObject:()=>({isNullObject:true}),load(){},items:[]})}}})};
"""
async def main():
    async with async_playwright() as p:
        b=await p.chromium.launch(); pg=await b.new_page(viewport={'width':340,'height':760})
        logs=[]; pg.on('console',lambda m: logs.append(m.type+': '+m.text)); pg.on('pageerror',lambda e: logs.append('ERR '+str(e)))
        await pg.route('**/office.js', lambda r: r.fulfill(body=MOCK, content_type='application/javascript'))
        await pg.goto('http://localhost:8765/taskpane.html'); await pg.wait_for_timeout(1500)
        await pg.screenshot(path='test/out/ui-1.png')
        # palette: fraction
        await pg.click('#palette button[title="Kesir"]'); await pg.keyboard.type('x+1'); await pg.keyboard.press('Tab'); await pg.keyboard.type('2')
        print('after palette:', await pg.eval_on_selector('#mf','e=>e.getValue("latex-unstyled")'))
        await pg.click('#insertBtn'); await pg.wait_for_timeout(300)
        print('status:', await pg.inner_text('#status'))
        print('ooxml len', await pg.evaluate('window.__ooxml.length'), (await pg.evaluate('window.__ooxml[0]||""'))[-700:])
        # typed input with decimal + functions
        await pg.eval_on_selector('#mf','e=>e.focus()'); await pg.keyboard.type('3,5+sin(x)'); await pg.wait_for_timeout(200); await pg.screenshot(path='test/out/ui-typed.png')
        print('typed:', await pg.eval_on_selector('#mf','e=>e.getValue("latex-unstyled")'))
        for tab in ['Analiz','Geometri','Matris']:
            await pg.click(f'.tab:text("{tab}")'); await pg.wait_for_timeout(200); await pg.screenshot(path=f'test/out/ui-{tab}.png')
        # every palette insertion converts?
        res = await pg.evaluate('''async()=>{const {PALETTE}=await import('./js/palette.js');const {latexToOmml}=await import('./js/omml.js');const k=(await import('./vendor/katex/katex.mjs')).default;
          const mf=document.getElementById('mf'); const bad=[];
          for(const g of PALETTE) for(const [l,ins,t] of g.items){ mf.setValue(''); mf.executeCommand(['insert',ins,{selectionMode:'placeholder',format:'latex'}]);
            let v=mf.getValue('latex-unstyled').replace(/\\\\placeholder(\\[[^\\]]*\\])?\\{\\}/g,'{a}');
            try{latexToOmml(k,v)}catch(e){bad.push(t+': '+v+' -> '+e.message)} }
          return bad;}''')
        print('palette failures:', res)
        print('\n'.join(l for l in logs if 'ERR' in l or 'error' in l)[:1500])
        await b.close()
asyncio.run(main())
