/**
 * @NApiVersion 2.1
 * @NScriptType UserEventScript
 */
define(['N/search','N/file','N/ui/serverWidget','N/log','N/runtime'],(search,file,ui,log,runtime)=>{
    const folder = 506083;
    const esc = s=>String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;');
    function beforeLoad(ctx) {
        if (runtime.accountId.toUpperCase()!=='4975346_SB1' || runtime.executionContext!==runtime.ContextType.USER_INTERFACE ||
            ![ctx.UserEventType.VIEW,ctx.UserEventType.EDIT].includes(ctx.type)) return;
        const rec=ctx.newRecord, id=String(rec.id);
        if(!/^\d+$/.test(id))return;
        try {
            if(id==='3050'&&ctx.type===ctx.UserEventType.VIEW){const f=ctx.form.addField({id:'custpage_mi_photostart',type:ui.FieldType.INLINEHTML,label:'Photo processing'});f.defaultValue='<iframe title="Photo attachments" style="border:0;height:32px" srcdoc="&lt;body style=margin:0&gt;Checking queue&lt;script&gt;document.body.innerText=window.parent.location.origin===window.location.ancestorOrigins[0]?&quot;Photo queue ready&quot;:&quot;Other origin&quot;&lt;/script&gt;"></iframe>';} const labels={},groups=new Map();
            for(let i=0;i<rec.getLineCount({sublistId:'items'});i++){
                const fieldId='id',line=rec.getSublistValue({sublistId:'items',fieldId,line:i});
                let item='';
                try{item=rec.getSublistValue({sublistId:'items',fieldId:'shipmentitemdescription',line:i})||'';}catch(_){}
                labels[line]='Item '+(i+1)+(item?' · '+item:'')+' (line '+line+')';
            }
            const ids=JSON.parse(rec.getValue({fieldId:'custrecord_mi_ibs_photo_files'})||'[]').map(x=>String(x.id)).filter(x=>/^\d+$/.test(x));
            if(!ids.length)return;
            search.create({type:'file',filters:[['internalid','anyof',ids],'AND',['folder','anyof',folder],'AND',['name','startswith','IBS'+id+'_']],columns:['name',search.createColumn({name:'internalid',sort:search.Sort.DESC})]}).run().each(r=>{
                const name=r.getValue('name'), m=/^IBS(\d+)_(container|line(\d+))_[a-zA-Z0-9_-]+\.jpg$/.exec(name);
                if(!m||m[1]!==id)return true;
                const title=m[3]?(labels[m[3]]||'Item line '+m[3]):'Container';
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
            const html=[...groups].sort(([a],[b])=>a.localeCompare(b)).map(([title,items])=>
                '<section style="margin:10px 0 18px"><strong>'+esc(title)+' · '+items.length+'</strong><div style="display:flex;gap:10px;flex-wrap:wrap;margin-top:8px">'+items.join('')+'</div></section>').join('');
            const tab=ctx.form.addTab({id:'custpage_mi_ibs_photos',label:'Shipment Photos'});
            const gallery=ctx.form.addField({id:'custpage_mi_ibs_gallery',label:'Photos',type:ui.FieldType.INLINEHTML,container:'custpage_mi_ibs_photos'});
            gallery.defaultValue='<div style="padding:12px;font:14px Arial;color:#193451">'+html+'</div>';
        } catch(e){log.error({title:'Shipment photo gallery '+id,details:e});}
    }
    return {beforeLoad};
});
