/**
 * @NApiVersion 2.1
 * @NScriptType UserEventScript
 */
define(['N/search','N/file','N/ui/serverWidget','N/log','N/runtime'],(search,file,ui,log,runtime)=>{
    const folder = 506083;
    const esc = s=>String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;');
    // Native Items rows are recycled when the user scrolls or sorts.
    function showLinePhotos(){
        const doc=window.parent.document;
        const host=window.frameElement.parentElement;
        const templates=new Map(Array.from(host.querySelectorAll('template[data-line]'),t=>[t.dataset.line,t]));
        const keyOf=cell=>cell.parentElement.querySelector('[data-automation-id="id"]')?.innerText.replace(/[^0-9]/g,'');
        let pending=false;
        function render(){
            pending=false;
            for(const cell of doc.querySelectorAll('[data-automation-id="shipmentitem"]')){
                const key=keyOf(cell),template=templates.get(key),old=cell.querySelector('.mi-photo-open');
                if(old&&old.dataset.line===key)continue;
                if(old){old.remove();cell.style.paddingRight='';}
                if(!template)continue;
                const button=doc.createElement('button');
                button.type='button';button.className='mi-photo-open';button.dataset.line=key;
                button.style.cssText='position:absolute;right:4px;top:3px;height:29px;padding:1px 5px;display:flex;align-items:center;gap:4px;border:1px solid #b4c8da;border-radius:5px;background:white;color:#124571;cursor:pointer;font:600 12px Arial';
                const preview=template.content.querySelector('img')?.cloneNode(true);
                if(preview){preview.style.cssText='width:26px;height:24px;object-fit:cover';preview.alt='';button.append(preview);}
                const count=template.content.childElementCount;
                button.append(String(count));
                button.title='View '+count+' photos for line '+key;
                button.setAttribute('aria-label',button.title);
                button.addEventListener('click',event=>{
                    try{
                    event.stopPropagation();
                    if(keyOf(cell)!==key){button.title='Line changed';return;}
                    const dialog=doc.createElement('dialog');
                    dialog.style.cssText='border:none;border-radius:12px;width:min(780px,85vw);max-height:78vh;padding:20px;color:#163451;font:14px Arial';
                    const close=doc.createElement('button');close.type='button';close.textContent='Close';close.style.float='right';
                    close.onclick=()=>dialog.close();dialog.onclose=()=>dialog.remove();
                    const heading=doc.createElement('strong');heading.textContent=template.dataset.title;
                    const grid=doc.createElement('div');
                    grid.style.cssText='display:flex;gap:10px;flex-wrap:wrap;margin-top:20px';
                    grid.append(template.content.cloneNode(true));dialog.append(close,heading,grid);
                    doc.body.append(dialog);dialog.showModal();
                    }catch(error){button.title=String(error.message).slice(0,100);}
                },true);
                if(window.parent.getComputedStyle(cell).position==='static')cell.style.position='relative';
                cell.style.paddingRight='65px';cell.append(button);
            }
        }
        const observer=new MutationObserver(()=>{
            if(!pending){pending=true;window.requestAnimationFrame(render);}
        });
        observer.observe(doc.body,{childList:true,subtree:true,characterData:true});
        window.addEventListener('pagehide',()=>observer.disconnect(),{once:true});
        render();
    }
    function beforeLoad(ctx) {
        if (runtime.accountId.toUpperCase()!=='4975346_SB1' || runtime.executionContext!==runtime.ContextType.USER_INTERFACE ||
            ![ctx.UserEventType.VIEW,ctx.UserEventType.EDIT].includes(ctx.type)) return;
        const rec=ctx.newRecord, id=String(rec.id);
        if(!/^\d+$/.test(id))return;
        try {
            const labels={},groups=new Map();
            for(let i=0;i<rec.getLineCount({sublistId:'items'});i++){
                const fieldId='id',line=rec.getSublistValue({sublistId:'items',fieldId,line:i});
                let item='';
                try{item=rec.getSublistValue({sublistId:'items',fieldId:'shipmentitemdescription',line:i})||'';}catch(_){}
                labels[line]='Item '+(i+1)+(item?' · '+item:'')+' (line '+line+')';
            }
            const index=JSON.parse(rec.getValue({fieldId:'custrecord_mi_ibs_photo_files'})||'[]');
            const refs=new Map(index.filter(x=>x&&/^[0-9]+$/.test(x.id)).map(x=>[String(x.id),x.target]));
            const ids=Array.from(refs.keys());
            if(!ids.length)return;
            search.create({type:'file',filters:[['internalid','anyof',ids],'AND',['folder','anyof',folder],'AND',['name','startswith','IBS'+id+'_']],columns:['name',search.createColumn({name:'internalid',sort:search.Sort.DESC})]}).run().each(r=>{
                const name=r.getValue('name'), m=/^IBS(\d+)_(container|line(\d+))_[a-zA-Z0-9_-]+\.jpg$/.exec(name);
                if(!m||m[1]!==id||refs.get(String(r.id))!==m[2])return true;
                const title=m[3]||'container';
                if(!groups.has(title))groups.set(title,[]);
                let content=esc(name);
                if(runtime.getCurrentScript().getRemainingUsage()>80){
                    try{
                        const url=esc(file.load({id:r.id}).url);
                        content='<a href="'+url+'" target="_blank" rel="noopener"><img loading="lazy" style="width:144px;height:108px;object-fit:contain;background:#eef3fa;border-radius:5px" alt="'+esc(name)+'" src="'+url+'"></a>';
                    }catch(_){}
                }
                groups.get(title).push(content);
                return true;
            });
            if(!groups.size)return;
            const containers=groups.get('container')||[];
            const thumbnails=containers.join('');
            const templates=[...groups].filter(([key])=>labels[key]).map(([key,images])=>
                '<template data-line="'+key+'" data-title="'+esc(labels[key])+'">'+images.join('')+'</template>').join('');
            const main=ctx.form.addField({id:'custpage_mi_ibs_mainphotos',label:'Container photos',type:ui.FieldType.INLINEHTML});
            const init=templates?'<iframe title="Item photo controls" style="position:absolute;width:1px;height:1px;border:0" tabindex="-1" aria-hidden="true" srcdoc="'+esc('<script>('+showLinePhotos.toString()+')();</script>')+'"></iframe>':'';
            main.defaultValue='<div id="mi-ibs-gallery" style="font:13px Arial;color:#193451"><strong>Container photos ('+containers.length+')</strong>'+
                '<div style="display:flex;gap:6px;overflow-x:auto;max-width:100%;margin-top:5px">'+
                (thumbnails.replace(/width:144px;height:108px/g,'width:78px;height:62px')||'No container photos')+'</div>'+templates+init+'</div>';
            const html=[...groups].sort(([a],[b])=>a.localeCompare(b)).map(([title,items])=>
                '<section style="margin:10px 0 18px"><strong>'+esc(title==='container'?'Container':labels[title]||'Item line '+title)+' · '+items.length+'</strong><div style="display:flex;gap:10px;flex-wrap:wrap;margin-top:8px">'+items.join('')+'</div></section>').join('');
            const tab=ctx.form.addTab({id:'custpage_mi_ibs_photos',label:'Shipment Photos'});
            const gallery=ctx.form.addField({id:'custpage_mi_ibs_gallery',label:'Photos',type:ui.FieldType.INLINEHTML,container:'custpage_mi_ibs_photos'});
            gallery.defaultValue='<div style="padding:12px;font:14px Arial;color:#193451">'+html+'</div>';
        } catch(e){log.error({title:'Shipment photo gallery '+id,details:e});}
    }
    return {beforeLoad};
});
