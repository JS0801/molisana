/**
 * @NApiVersion 2.1
 * @NScriptType UserEventScript
 */
define(['N/search','N/file','N/ui/serverWidget','N/log','N/runtime'],(search,file,ui,log,runtime)=>{
    const folder = 506083;
    const esc = s=>String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;');
    function photoPanel(id,endpoint){
        if(window.parent!==window.top || window.parent.location.hostname!=='4975346-sb1.app.netsuite.com')return;
        const notice=document.getElementById('state');
        async function request(action,params,payload){
            const address=new URL(endpoint,window.parent.location.origin);
            address.searchParams.set('action',action);
            for(const [key,value] of Object.entries(params))address.searchParams.set(key,value);
            const options={credentials:'same-origin',cache:'no-store',redirect:'error'};
            if(payload)Object.assign(options,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(payload)});
            const response=await fetch(address,options);
            const result=await response.json();
            if(!result.ok)throw Error('Photo request unavailable');
            return result.data;
        }
        const withFileLock=fn=>navigator.locks?navigator.locks.request('mi-ibs-files',fn):fn();
        async function linkPhotos(id,notice,ids){
            const frame=document.createElement('iframe');
            frame.style.cssText='position:fixed;left:-10000px;top:0;width:1450px;height:860px';
            const pause=ms=>new Promise(resolve=>setTimeout(resolve,ms));
            async function waitFor(test,stage){
                const until=Date.now()+18000;
                do{const result=await test();if(result)return result;await pause(250);}while(Date.now()<until);
                throw Error(stage);
            }
            const url='/app/accounting/transactions/shipping/inboundshipment/inboundshipment.nl?id='+encodeURIComponent(id)+'&compid=4975346_SB1';
            async function openFiles(){
                const previous=frame.contentDocument;
                frame.src=url;
                if(!frame.isConnected)document.body.append(frame);
                const doc=await waitFor(()=>frame.contentDocument!==previous&&frame.contentDocument?.URL.includes('inboundshipment.nl?')&&frame.contentDocument,'shipment');
                const tab=name=>Array.from(doc.querySelectorAll('[role=tab]')).find(el=>el.innerText.trim()===name);
                (await waitFor(()=>tab('Communication'),'Communication')).click();
                const panel=()=>doc.querySelector('[data-automation-id="mediaitem"]');
                await waitFor(()=>panel()||tab('Files'),'Files');
                if(!panel())tab('Files').click();
                await waitFor(()=>panel()?.querySelector('input')&&panel().querySelector('button[data-automation-id="NLMediaItemListMachine.addmediaitem"]'),'file picker');
                await pause(1400);
                return panel;
            }
            // NetSuite virtualizes the Files grid. Check each viewport before adding or verifying.
            async function filenames(panel){
                const names=new Set();
                const root=panel(),win=root.ownerDocument.defaultView;
                const grid=Array.from(root.querySelectorAll('div')).find(el=>el.clientHeight>40&&el.scrollHeight>el.clientHeight&&/auto|scroll/.test(win.getComputedStyle(el).overflowY));
                const collect=()=>root.querySelectorAll('button[aria-label]').forEach(b=>names.add(b.getAttribute('aria-label')));
                if(!grid){collect();return names;}
                try{
                    for(let pos=0;;pos+=Math.max(1,Math.floor(grid.clientHeight*0.8))){
                        if(!grid.isConnected||!grid.clientHeight||pos>100000)throw Error('Incomplete Files list');
                        grid.scrollTop=pos;
                        await pause(300);
                        collect();
                        if(grid.scrollTop+grid.clientHeight>=grid.scrollHeight-1)break;
                        if(pos>0&&grid.scrollTop<pos-1)throw Error('Files list unavailable');
                    }
                }finally{grid.scrollTop=0;}
                return names;
            }
            try{
                notice.textContent='Checking Communication → Files…';
                const names=await request('photoList',{shipmentId:id,photoNames:'T',pendingIds:ids?ids.join(','):''});
                if(!names.length){notice.textContent='No queued photos.';return;}
                let panel=await openFiles(),added=0;
                for(const name of names){
                    if((await filenames(panel)).has(name))continue;
                    notice.textContent='Linking '+name.slice(-10)+' to Files…';
                    const input=panel().querySelector('input'),win=input.ownerDocument.defaultView;
                    const button=panel().querySelector('button[data-automation-id="NLMediaItemListMachine.addmediaitem"]');
                    input.focus();
                    Object.getOwnPropertyDescriptor(win.HTMLInputElement.prototype,'value').set.call(input,name);
                    input.dispatchEvent(new win.InputEvent('input',{bubbles:true,data:name,inputType:'insertText'}));
                    await pause(1500);
                    const option=Array.from(input.ownerDocument.querySelectorAll('[role=option]')).find(el=>el.innerText.trim()===name);
                    if(option)option.click();
                    button.focus();input.blur();
                    await pause(1800);
                    if(input.value!==name||button.disabled)throw Error('file selection');
                    button.click();
                    await waitFor(async()=>(await filenames(panel)).has(name),'attachment');
                    added++;
                }
                if(added){notice.textContent='Verifying Files…';panel=await openFiles();}
                const linked=await filenames(panel);
                const verified=names.filter(name=>linked.has(name)).length;
                if(verified!==names.length)throw Error('verification '+verified+'/'+names.length);
                const fileIds=ids||(await request('pendingPhotos',{}))[id]||[];
                if(fileIds.length && await request('linkedPhotos',{}, {shipmentId:id,ids:fileIds,names})!==names.length)throw Error('Queue acknowledgement');
                notice.textContent=verified+' verified in Files. Refresh for updated list.';
            }catch(e){notice.textContent='Photo linking pending. Check Files permissions or reload the shipment.';}
            finally{frame.remove();}
        }

        async function check(){
            try{
                await withFileLock(async()=>{
                    const queue=await request('pendingPhotos',{shipmentId:id});
                    if(queue[id]?.length)await linkPhotos(id,notice,queue[id].slice(0,15));
                    else if(!notice.textContent.includes('verified'))notice.textContent='No queued photos.';
                });
                setTimeout(check,60000);
            }catch(e){notice.textContent='Photo check unavailable. Check access.';}
        }
        check();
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
            const ids=JSON.parse(rec.getValue({fieldId:'custrecord_mi_ibs_photo_files'})||'[]').map(x=>String(x.id)).filter(x=>/^\d+$/.test(x));
            if(ctx.type===ctx.UserEventType.VIEW){
                const endpoint='/app/site/hosting/scriptlet.nl?script=3495&deploy=1&compid=4975346_SB1';
                const panel=ctx.form.addField({id:'custpage_mi_photostart',type:ui.FieldType.INLINEHTML,label:'Photo attachments'});
                const content='<body style="margin:0;font:12px Arial;color:#345"><span id="state" role="status">Checking photos…</span><script>('+photoPanel.toString()+')('+JSON.stringify(id)+','+JSON.stringify(endpoint)+');</script></body>';
                panel.defaultValue='<iframe title="Photo attachments" style="border:0;width:100%;height:34px" srcdoc="'+esc(content)+'"></iframe>';
            }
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
