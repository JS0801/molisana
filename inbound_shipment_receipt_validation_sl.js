/**
 * @NApiVersion 2.1
 * @NScriptType Suitelet
 */
define(['N/search', 'N/record', 'N/runtime', 'N/url', 'N/file', 'N/log', 'N/format', 'N/crypto', 'N/encode','N/cache','N/render'],
(search, record, runtime, url, file, log, format, crypto, encode, cache, pdfRender) => {
    const TITLE = 'Inbound Shipment Receipt Validation (Admin)';
    const TRANSIT_FIELD = 'custrecord_transit_status';
    const VOYAGE_FIELD = 'custrecord_voyage_reference';
    const CONTAINER_TYPE_FIELD = 'custrecord_mi_container_type';
    // Active values verified in NetSuite custom lists 1625 and 1626.
    const DROPDOWN_OPTIONS = {
        containerType:[{id:'1',name:'Ambient'},{id:'2',name:'Temp Control'},{id:'3',name:'REEFER'}],
        qcStatus:[{id:'6',name:'Pending Image Check'},{id:'7',name:'Pending QC Review P&I'},{id:'2',name:'To Be Labelled'},
            {id:'4',name:'QC Released'},{id:'5',name:'QC Deviated'}]
    };
    const SHIPMENT_FIELDS = [
        {field:'custrecord_mi_ibs_shipper_name',key:'shipperName',original:'shipperNameOriginal',label:'Shipper Name',text:true,maxLength:300,highlightBlank:true},
        {field:'custrecord_mi_ibs_port_dest',key:'portDestination',original:'portDestinationOriginal',label:'Port Destination',options:[
            {id:'1',name:'Montreal'},{id:'2',name:'Halifax'},{id:'3',name:'NY'},{id:'4',name:'Philadelphia'},
            {id:'5',name:"St John's"},{id:'6',name:'Syracuse'}
        ]},
        {field:'custrecord_mi_ibs_customs_cleared',key:'customsCleared',original:'customsClearedOriginal',label:'Customs Cleared',options:[{id:'Yes',name:'Yes'},{id:'No',name:'No'}],highlightBlank:true},
        {field:'custrecord_mi_ibs_pickup_number',key:'pickupNumber',original:'pickupNumberOriginal',label:'Pickup Number',text:true,maxLength:300,highlightBlank:true},
        {field:'custrecord_mi_ibs_ocean_date',key:'oceanDate',original:'oceanDateOriginal',label:'Ocean',date:true},
        {field:'custrecord_mi_ibs_yard_date',key:'yardDate',original:'yardDateOriginal',label:'Yard',date:true},
        {field:'custrecord_mi_ibs_port_date',key:'portDate',original:'portDateOriginal',label:'Port',date:true},
        {field:'custrecord_mi_ibs_terminal_date',key:'terminalDate',original:'terminalDateOriginal',label:'Terminal',date:true},
        {field:'custrecord_inbship_empty_at_terminal',key:'emptiedDate',original:'emptiedDateOriginal',label:'Emptied',date:true}
    ];
    const HEADER_EDITS = [
        ...SHIPMENT_FIELDS,
        {field:CONTAINER_TYPE_FIELD,key:'containerType',original:'containerTypeOriginal',label:'Container Type',
            ids:['', ...DROPDOWN_OPTIONS.containerType.map(option => option.id)]},
        {field:VOYAGE_FIELD,key:'voyage',original:'voyageOriginal',label:'Voyage Reference',maxLength:300,highlightBlank:true},
        {field:'shipmentmemo',searchField:'memo',key:'memo',original:'memoOriginal',label:'Memo',maxLength:4000},
        {field:'custrecord_mi_assigned_lumper', key:'lumper', original:'lumperOriginal', label:'Assigned Lumper', ids:['','1','2']},
        {field:'custrecord_mi_drayage', key:'drayage', original:'drayageOriginal', label:'Assigned Drayage', ids:['','1','2']}
    ];
    const SEAL_FIELD = 'custrecord158';
    const LABEL_INSTRUCTIONS_FIELD = 'custrecord_mi_label_instructions';
    const PURCHASE_MEMO_FIELD = 'custitem4';
    const ITEM_MEMO_FIELD = 'custrecord_mi_ibs_item_memo';
    const ITEM_MEMO_MAX_LENGTH = 300;
    const QC_FIELD = 'custrecord_mi_qc_status';
    const SHIPMENT_STATUSES = [
        {id:'inTransit',name:'In Transit'},
        {id:'partiallyReceived',name:'Partially Received'},
        {id:'received',name:'Received'},
        {id:'toBeShipped',name:'To Be Shipped',allOnly:true},
        {id:'closed',name:'Closed',allOnly:true}
    ];
    const PARAM = 'custscript_ibs_validation_search';
    let lineMaps = new WeakMap();
    const EPSILON = 0.00000001;
    const HEADER_FIELDS = [...SHIPMENT_FIELDS.map(config => config.field), 'internalid', 'shipmentnumber', 'custrecord157', SEAL_FIELD,
        'expectedshippingdate', 'custrecord_port_eta', 'vesselnumber', 'memo', 'custrecord_mi_container_type', 'custrecord_conatiner_images', 'custrecord_transit_status', 'custrecord_mi_assigned_lumper', 'custrecord_mi_drayage', VOYAGE_FIELD];
    const text = value => value == null ? '' : String(value);
    const join = column => text(column.join).toLowerCase();
    const esc = value => text(value).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
    const yes = value => value === true || value === 'T';
    const number = value => Number(value || 0);


    // Shared employee portal session. Validate before every page, list and save request.
    const PORTAL_ACCESS_ID = '9';
    const LOGIN_URL = 'https://4975346.extforms.netsuite.com/app/site/hosting/scriptlet.nl?script=2110&deploy=1&compid=4975346&ns-at=AAEJ7tMQamzukv1WMqTK6i2c27bRetbrd2MDLjhDgPPFOawMxCo';
    const EXTERNAL_URL = 'https://4975346.extforms.netsuite.com/app/site/hosting/scriptlet.nl?script=3495&deploy=1&compid=4975346&ns-at=AAEJ7tMQ8nTb-9Qu7pCoGOC_hbiFEQOotVbdudkFYvolLxZPpMA';
    const TOKEN_TTL_MS = 30 * 60 * 1000;

    function authenticate(context) {
        const req = context.request;
        const p = req.parameters || {};
        const user = runtime.getCurrentUser();
        const userId = text(user.id);
        // Match the existing portal: authenticated internal users do not need a portal token.
        // External URL markers still require login when the execution identity is privileged.
        const externalUrl = /\.extforms\.netsuite\.com(?:[/:?]|$)/i.test(text(req.url)) || !!p['ns-at'];
        const anonymous = ['', '0', '-4', 'null', 'undefined'].includes(userId.trim());
        const external = externalUrl || anonymous;
        if (!external) return {userId, external:false};
        const secret = text(runtime.getCurrentScript().getParameter({name:'custscript_portal_secret'}) || 'change-me');
        const empid = text(p.empid), ts = text(p.ts), sig = text(p.sig);
        const age = Date.now() - Number(ts);
        let valid = /^[1-9]\d*$/.test(empid) && /^\d+$/.test(ts) && /^[a-f0-9]{64}$/i.test(sig) &&
            Number.isSafeInteger(Number(ts)) && age >= 0 && age <= TOKEN_TTL_MS;
        if (valid) {
            const hash = crypto.createHash({algorithm:crypto.HashAlg.SHA256});
            hash.update({input:empid + '|' + ts + '|' + secret});
            valid = hash.digest({outputEncoding:encode.Encoding.HEX}) === sig;
        }
        if (!valid) {
            denyAccess(context, 'Session expired or login required. Please log in again.', true);
            return null;
        }
        let employee;
        try {
            employee = search.lookupFields({type:search.Type.EMPLOYEE, id:empid,
                columns:['isinactive', 'custentity_external_portal_access']});
        } catch (_) {
            denyAccess(context, 'Your employee portal access is unavailable.', false);
            return null;
        }
        const access = employee.custentity_external_portal_access;
        const ids = Array.isArray(access) ? access.map(v => text(v && v.value !== undefined ? v.value : v)) : text(access).split(',').map(v => v.trim());
        if (yes(employee.isinactive) || !ids.includes(PORTAL_ACCESS_ID)) {
            denyAccess(context, 'You do not have access to Inbound Shipment Receipt Validation (Admin).', false);
            return null;
        }
        return {userId:empid, external:true, ts, sig};
    }

    function denyAccess(context, message, loginRequired) {
        if (context.request.parameters.action) {
            writeJson(context, {ok:false, error:message, code:loginRequired ? 'LOGIN_REQUIRED' : 'ACCESS_DENIED', loginUrl:LOGIN_URL});
            return;
        }
        context.response.setHeader({name:'Cache-Control',value:'no-store'});
        context.response.write('<!DOCTYPE html><html><head><meta charset="utf-8"><title>Portal access</title></head><body><h2>' + esc(message) +
            '</h2><p><a href="' + esc(LOGIN_URL) + '">Go to portal login</a></p>' +
            (loginRequired ? '<script>window.location.replace(' + JSON.stringify(LOGIN_URL) + ');</script>' : '') + '</body></html>');
    }

    function sessionEndpoint(session) {
        if (!session.external) return url.resolveScript({scriptId:runtime.getCurrentScript().id, deploymentId:runtime.getCurrentScript().deploymentId});
        return EXTERNAL_URL + '&empid=' + encodeURIComponent(session.userId) + '&ts=' + encodeURIComponent(session.ts) + '&sig=' + encodeURIComponent(session.sig);
    }

    function onRequest(context) {
        const action = context.request.parameters.action || '';
        const started = Date.now();
        lineMaps = new WeakMap();
        try {
            const session = authenticate(context);
            if (!session) return;
            context.response.setHeader({name:'Cache-Control',value:'no-store'});
            context.response.setHeader({name:'Referrer-Policy',value:'no-referrer'});
            if (!action) {
                context.response.write(buildPage(sessionEndpoint(session)));
                return;
            }
            if(action==='containerPacket' && context.request.method==='POST'){
                const data=containerPacket(JSON.parse(context.request.body||'{}').ids,runtime.getCurrentScript().getParameter({name:PARAM}));
                writeJson(context,{ok:true,data});return;
            }
            let result;
            if((action==='previewReceipt'||action==='confirmReceipt') && context.request.method==='POST')
                result=receiveShipment(action,JSON.parse(context.request.body||'{}'),session);
            else if((action==='attachPhoto'||action==='removePhoto') && context.request.method==='POST') result=shipmentPhotos(action,JSON.parse(context.request.body||'{}'),session.userId);
            else if(action==='photoList'||action==='photoRead') result=shipmentPhotos(action,context.request.parameters,session.userId);
            else if (action === 'list') result = readSearch(context.request.parameters);
            else if (action === 'save' && context.request.method === 'POST') {
                result = saveDetails(JSON.parse(context.request.body || '{}'), session.userId);
            } else throw Error('Invalid request.');
            writeJson(context, {ok: true, data: result});
        } catch (error) {
            log.error({title: 'IBS validation: ' + (action || 'page'), details: error});
            if (action) writeJson(context, {ok: false, error: error.message || text(error)});
            else context.response.write('<h2>' + esc(TITLE) + '</h2><p>' + esc(error.message) + '</p>');
        } finally {
            log.debug({title: 'IBS request timing', details: {action: action || 'page', milliseconds: Date.now() - started, remainingUsage: runtime.getCurrentScript().getRemainingUsage()}});
        }
    }

    function writeJson(context, value) {
        context.response.setHeader({name: 'Content-Type', value: 'application/json; charset=UTF-8'});
        context.response.setHeader({name: 'Cache-Control', value: 'no-store'});
        context.response.write(JSON.stringify(value));
    }

    // Load the configured search; keep its existing filters and column labels.
    const PHOTO_FOLDER=508112;
    function shipmentPhotos(action,p,actor) {
        if(runtime.accountId.toUpperCase()!=='4975346') throw Error('Check photo storage configuration.');
        const id=validId(p.shipmentId),line=p.lineId?validId(p.lineId):'';
        const scope=search.load({id:runtime.getCurrentScript().getParameter({name:PARAM})});
        const extra=[search.createFilter({name:'internalid',operator:search.Operator.ANYOF,values:id})];
        if(action==='attachPhoto'||action==='removePhoto') extra.push(search.createFilter({name:'status',operator:search.Operator.ANYOF,values:'inTransit'}));
        scope.filters=scope.filters.filter(c=>c.join||c.name!=='status').concat(extra);
        if(!scope.run().getRange({start:0,end:1}).length)throw Error('Shipment unavailable or no longer editable. Refresh.');
        const shipment=record.load({type:'inboundshipment',id});
        if(line)findLine(shipment,line);
        const fieldId='custrecord_mi_ibs_photo_files';
        const photos=JSON.parse(shipment.getValue({fieldId})||'[]');
        const target=line?'line'+line:'container';
        const prefix='IBS'+id+'_'+target+'_';
        const owned=photos.filter(x=>x.target===target);
        if(action==='photoList')return owned.map(x=>String(x.id));
        if(action==='photoRead'){
            if(!owned.some(x=>String(x.id)===validId(p.fileId)))throw Error('Photo unavailable.');
            const f=file.load({id:validId(p.fileId)});
            if(Number(f.folder)!==PHOTO_FOLDER||!f.name.startsWith(prefix)||f.fileType!==file.Type.JPGIMAGE) throw Error('Photo unavailable.');
            return f.getContents();
        }
        const saveIndex=()=>{
            const value=JSON.stringify(photos);
            if(value.length>100000)throw Error('Shipment photo field is full.');
            shipment.setValue({fieldId,value});
            shipment.save({enableSourcing:false,ignoreMandatoryFields:false});
        };
        const selected=action==='removePhoto'?validId(p.fileId):(p.replaceId?validId(p.replaceId):'');
        const index=selected?photos.findIndex(x=>x.target===target&&String(x.id)===selected):-1;
        if(action==='removePhoto'){
            if(index<0)throw Error('Photo already changed. Reopen the gallery.');
            photos.splice(index,1);
            saveIndex();
            log.audit({title:'IBS photo reference removed',details:{id,target,fileId:selected,actor}});
            return {removed:selected};
        }
        const bytes=p.jpeg;
        if(typeof bytes!=='string'||bytes.length>1500000||!bytes.startsWith('/9j/')||bytes.length%4||/[^A-Za-z0-9+/=]/.test(bytes))throw Error('Choose a smaller JPEG image.');
        if(!/^[a-f0-9]{32}$/.test(p.token))throw Error('Invalid photo identifier.');
        const name=prefix+p.token+'.jpg';
        const existing=owned.find(x=>x.token===p.token);
        if(existing)return {fileId:String(existing.id)};
        if(selected&&index<0)throw Error('Photo already changed. Reopen the gallery.');
        if(index<0&&photos.length>=800)throw Error('The shipment photo index is full.');
        const shipmentNo=shipment.getValue({fieldId:'shipmentnumber'})||'';
        const f=file.create({name,fileType:file.Type.JPGIMAGE,contents:bytes,folder:PHOTO_FOLDER,isOnline:false,
            description:'Inbound shipment '+shipmentNo+' (ID '+id+') · '+(line?'Item image · Line key '+line:'Container image')+' · Employee '+actor});
        const fileId=f.save();
        try{
            const entry={target,id:String(fileId),token:p.token};
            if(index<0)photos.push(entry);
            else photos[index]=entry;
            saveIndex();
        }catch(e){
            try{file.delete({id:fileId});}catch(cleanup){log.error({title:'Unattached photo '+fileId,details:cleanup});}
            throw e;
        }
        log.audit({title:index<0?'IBS photo saved':'IBS photo replaced',details:{id,target,fileId,previousId:selected,actor}});
        return {fileId:String(fileId)};
    }

    // Render the saved-search template once per shipment. Never mix headers across containers.
    function containerPacket(raw, scopeId) {
        if (!Array.isArray(raw) || !raw.length) throw Error('Select a shipment to print.');
        const ids = Array.from(new Set(raw.map(x=>validId(x))));
        const sheet = "<pbr/><table style=\"width:100%;font-family:Helvetica;font-size:10pt\"><tr><td style=\"width:4%;height:1pt;padding:0;font-size:1pt\">&#160;</td><td style=\"width:96%;height:1pt;padding:0;font-size:1pt\">&#160;</td></tr><tr><td colspan=\"2\" align=\"center\" style=\"font-size:17pt;padding:4pt 0 8pt 0\"><b>CONTAINER CONDITION CHECKLIST</b></td></tr><tr><td colspan=\"2\" style=\"border-top:0.7pt solid #666666;font-size:12pt;font-weight:bold;padding:7pt 0 4pt 0\"><b>1. SEAL</b></td></tr><tr><td width=\"18pt\" style=\"padding:3pt 2pt 2pt 0\"><table width=\"9pt\" style=\"width:9pt\"><tr><td style=\"border:0.7pt solid black;height:8pt;padding:0;font-size:1pt\">&#160;</td></tr></table></td><td style=\"padding:2pt 0 5pt 0;align:left\">Container seal is intact on arrival (or exception documented)</td></tr><tr><td width=\"18pt\" style=\"padding:3pt 2pt 2pt 0\"><table width=\"9pt\" style=\"width:9pt\"><tr><td style=\"border:0.7pt solid black;height:8pt;padding:0;font-size:1pt\">&#160;</td></tr></table></td><td style=\"padding:2pt 0 5pt 0;align:left\">Physical seal number matches the seal number we have on record</td></tr><tr><td colspan=\"2\" style=\"padding:4pt 0 7pt 0;font-weight:bold\"><b>FAIL = NOTIFY OFFICE AND HOLD</b></td></tr><tr><td colspan=\"2\" style=\"border-top:0.7pt solid #666666;font-size:12pt;font-weight:bold;padding:7pt 0 4pt 0\"><b>2. CONTAINER CONDITION AFTER OPEN</b></td></tr><tr><td width=\"18pt\" style=\"padding:3pt 2pt 2pt 0\"><table width=\"9pt\" style=\"width:9pt\"><tr><td style=\"border:0.7pt solid black;height:8pt;padding:0;font-size:1pt\">&#160;</td></tr></table></td><td style=\"padding:2pt 0 5pt 0;align:left\">No evidence of water ingress or holes in the container</td></tr><tr><td width=\"18pt\" style=\"padding:3pt 2pt 2pt 0\"><table width=\"9pt\" style=\"width:9pt\"><tr><td style=\"border:0.7pt solid black;height:8pt;padding:0;font-size:1pt\">&#160;</td></tr></table></td><td style=\"padding:2pt 0 5pt 0;align:left\">No odor</td></tr><tr><td width=\"18pt\" style=\"padding:3pt 2pt 2pt 0\"><table width=\"9pt\" style=\"width:9pt\"><tr><td style=\"border:0.7pt solid black;height:8pt;padding:0;font-size:1pt\">&#160;</td></tr></table></td><td style=\"padding:2pt 0 5pt 0;align:left\">No pest activity</td></tr><tr><td width=\"18pt\" style=\"padding:3pt 2pt 2pt 0\"><table width=\"9pt\" style=\"width:9pt\"><tr><td style=\"border:0.7pt solid black;height:8pt;padding:0;font-size:1pt\">&#160;</td></tr></table></td><td style=\"padding:2pt 0 5pt 0;align:left\">Transport conditions verified (Ambient / Temp-Control / REEFER)</td></tr><tr><td width=\"18pt\" style=\"padding:3pt 2pt 2pt 0\"><table width=\"9pt\" style=\"width:9pt\"><tr><td style=\"border:0.7pt solid black;height:8pt;padding:0;font-size:1pt\">&#160;</td></tr></table></td><td style=\"padding:2pt 0 5pt 0;align:left\">If Temp-Control or REEFER: temperature taken upon open is within range</td></tr><tr><td width=\"18pt\" style=\"padding:3pt 2pt 2pt 0\"><table width=\"9pt\" style=\"width:9pt\"><tr><td style=\"border:0.7pt solid black;height:8pt;padding:0;font-size:1pt\">&#160;</td></tr></table></td><td style=\"padding:2pt 0 5pt 0;align:left\">If Temp-Control or REEFER: Temp Tale device given to Chris / Rebecca for review</td></tr><tr><td width=\"18pt\" style=\"padding:3pt 2pt 2pt 0\"><table width=\"9pt\" style=\"width:9pt\"><tr><td style=\"border:0.7pt solid black;height:8pt;padding:0;font-size:1pt\">&#160;</td></tr></table></td><td style=\"padding:2pt 0 5pt 0;align:left\">No freeze or heat excursion outside product tolerance</td></tr><tr><td colspan=\"2\" style=\"padding:4pt 0 7pt 0;font-weight:bold\"><b>FAIL = NOTIFY OFFICE AND HOLD</b></td></tr><tr><td colspan=\"2\" style=\"border-top:0.7pt solid #666666;font-size:12pt;font-weight:bold;padding:7pt 0 4pt 0\"><b>3. PRODUCT ASSESSMENT</b></td></tr><tr><td width=\"18pt\" style=\"padding:3pt 2pt 2pt 0\"><table width=\"9pt\" style=\"width:9pt\"><tr><td style=\"border:0.7pt solid black;height:8pt;padding:0;font-size:1pt\">&#160;</td></tr></table></td><td style=\"padding:2pt 0 5pt 0;align:left\">No broken glass</td></tr><tr><td width=\"18pt\" style=\"padding:3pt 2pt 2pt 0\"><table width=\"9pt\" style=\"width:9pt\"><tr><td style=\"border:0.7pt solid black;height:8pt;padding:0;font-size:1pt\">&#160;</td></tr></table></td><td style=\"padding:2pt 0 5pt 0;align:left\">No product spill / leakage</td></tr><tr><td width=\"18pt\" style=\"padding:3pt 2pt 2pt 0\"><table width=\"9pt\" style=\"width:9pt\"><tr><td style=\"border:0.7pt solid black;height:8pt;padding:0;font-size:1pt\">&#160;</td></tr></table></td><td style=\"padding:2pt 0 5pt 0;align:left\">No broken cases</td></tr><tr><td width=\"18pt\" style=\"padding:3pt 2pt 2pt 0\"><table width=\"9pt\" style=\"width:9pt\"><tr><td style=\"border:0.7pt solid black;height:8pt;padding:0;font-size:1pt\">&#160;</td></tr></table></td><td style=\"padding:2pt 0 5pt 0;align:left\">No swelling or popping lids</td></tr><tr><td width=\"18pt\" style=\"padding:3pt 2pt 2pt 0\"><table width=\"9pt\" style=\"width:9pt\"><tr><td style=\"border:0.7pt solid black;height:8pt;padding:0;font-size:1pt\">&#160;</td></tr></table></td><td style=\"padding:2pt 0 5pt 0;align:left\">Product on the container matches the product expected</td></tr><tr><td width=\"18pt\" style=\"padding:3pt 2pt 2pt 0\"><table width=\"9pt\" style=\"width:9pt\"><tr><td style=\"border:0.7pt solid black;height:8pt;padding:0;font-size:1pt\">&#160;</td></tr></table></td><td style=\"padding:2pt 0 5pt 0;align:left\">Counts match expected quantities</td></tr><tr><td width=\"18pt\" style=\"padding:3pt 2pt 2pt 0\"><table width=\"9pt\" style=\"width:9pt\"><tr><td style=\"border:0.7pt solid black;height:8pt;padding:0;font-size:1pt\">&#160;</td></tr></table></td><td style=\"padding:2pt 0 5pt 0;align:left\">All product flagged for labelling has been marked and set aside</td></tr><tr><td width=\"18pt\" style=\"padding:3pt 2pt 2pt 0\"><table width=\"9pt\" style=\"width:9pt\"><tr><td style=\"border:0.7pt solid black;height:8pt;padding:0;font-size:1pt\">&#160;</td></tr></table></td><td style=\"padding:2pt 0 5pt 0;align:left\">All product flagged QC pic / check has been photographed and sent for review</td></tr><tr><td width=\"18pt\" style=\"padding:3pt 2pt 2pt 0\"><table width=\"9pt\" style=\"width:9pt\"><tr><td style=\"border:0.7pt solid black;height:8pt;padding:0;font-size:1pt\">&#160;</td></tr></table></td><td style=\"padding:2pt 0 5pt 0;align:left\">All product flagged as damaged have been photographed with sufficient images posted to the INBOOUND teams channel</td></tr><tr><td colspan=\"2\" style=\"padding:4pt 0 7pt 0;font-weight:bold\"><b>FAIL = REPORT TO OFFICE WITH PICTURES</b></td></tr><tr><td colspan=\"2\" style=\"border-top:0.7pt solid #666666;font-size:12pt;font-weight:bold;padding:7pt 0 4pt 0\"><b>4. RELEASE AUTHORIZATION</b></td></tr><tr><td width=\"18pt\" style=\"padding:3pt 2pt 2pt 0\"><table width=\"9pt\" style=\"width:9pt\"><tr><td style=\"border:0.7pt solid black;height:8pt;padding:0;font-size:1pt\">&#160;</td></tr></table></td><td style=\"padding:2pt 0 5pt 0;align:left\">All checklist items pass</td></tr><tr><td width=\"18pt\" style=\"padding:3pt 2pt 2pt 0\"><table width=\"9pt\" style=\"width:9pt\"><tr><td style=\"border:0.7pt solid black;height:8pt;padding:0;font-size:1pt\">&#160;</td></tr></table></td><td style=\"padding:2pt 0 5pt 0;align:left\">If checklist items failed, proper procedures were followed</td></tr><tr><td colspan=\"2\" style=\"padding:8pt 0 0 0\">Date  ____________________________________</td></tr><tr><td colspan=\"2\" style=\"padding:8pt 0 0 0\">Signature  ____________________________________</td></tr></table>";
        const scope = search.load({id:scopeId});
        scope.filters = scope.filters.filter(f=>f.join || f.name!=='status').concat(search.createFilter({name:'internalid',operator:search.Operator.ANYOF,values:ids}));
        const col=search.createColumn({name:'internalid',summary:search.Summary.GROUP});
        scope.columns=[col];
        const visible=new Set();
        scope.run().each(row=>{visible.add(text(row.getValue(col)));return true;});
        if(ids.some(id=>!visible.has(id))) throw Error('A selected shipment is unavailable. Refresh and select again.');
        const saved=search.load({id:'customsearch_container_receipt_3'});
        const filters=saved.filters.slice();
        // Receipt joins can repeat a shipment line for every lot or bin.
        const line=search.createColumn({name:'inboundshipmentitemid'});
        saved.columns=saved.columns.concat(line);
        const packets=ids.map(id=>{
            if(runtime.getCurrentScript().getRemainingUsage()<85)throw Error('Select fewer containers per PDF.');
            saved.filters=filters.concat(search.createFilter({name:'internalid',operator:search.Operator.ANYOF,values:id}));
            const rows=[],seen=new Set();
            let count=0;
            saved.run().each(row=>{
                if(++count>=4000)throw Error('Too many joined rows for shipment '+id+'.');
                const key=text(row.getValue(line));
                if(!key)throw Error('Missing shipment line ID on shipment '+id+'.');
                if(!seen.has(key)){seen.add(key);rows.push(row);}
                return true;
            });
            if(!rows.length)throw Error('No printable items for shipment '+id+' in the container receipt search.');
            const renderer=pdfRender.create();
            renderer.setTemplateById({id:123});
            renderer.addSearchResults({templateName:'results',searchResult:rows});
            const xml=renderer.renderAsString();
            const start=xml.indexOf('<pdf>'),end=xml.lastIndexOf('</body>');
            if(start<0||end<start||!xml.includes('Count Work'))throw Error('Review the Molisana container receipt template before printing.');
            return xml.slice(start,end)+sheet+'</body></pdf>';
        });
        const pdf=pdfRender.xmlToPdf({xmlString:'<?xml version="1.0"?><!DOCTYPE pdf PUBLIC "-//big.faceless.org//report" "report-1.1.dtd"><pdfset>'+packets.join('')+'</pdfset>'});
        return {pdf:pdf.getContents()};
    }

    function readSearch(filters = {}) {
        const searchId = runtime.getCurrentScript().getParameter({name: PARAM});
        if (!searchId) throw Error('Set the deployment parameter ' + PARAM + ' to your inbound shipment saved search ID.');
        const saved = search.load({id: searchId});
        if (text(saved.searchType).toLowerCase() !== 'inboundshipment') throw Error('The configured search must be an Inbound Shipment search.');
        if (saved.columns.some(c => c.summary)) throw Error('Use a detail saved search without summary/group columns.');
        const columns = saved.columns.filter(c => !(join(c) === 'inboundshipmentitem' && ['internalid', 'id'].includes(c.name)));
        // Replace the legacy seal field in its existing column position.
        const legacySealIndex = columns.findIndex(c => !join(c) && c.name === 'custrecord_seal_number_custom');
        const actualSealIndex = columns.findIndex(c => !join(c) && c.name === SEAL_FIELD);
        if (legacySealIndex >= 0 && actualSealIndex >= 0) columns.splice(legacySealIndex, 1);
        else if (legacySealIndex >= 0) columns[legacySealIndex] = search.createColumn({name:SEAL_FIELD,label:'Seal Number'});
        else if (actualSealIndex < 0) {
            const containerIndex = columns.findIndex(c => !join(c) && c.name === 'custrecord157');
            columns.splice(containerIndex < 0 ? columns.length : containerIndex + 1, 0,
                search.createColumn({name:SEAL_FIELD,label:'Seal Number'}));
        }
        if (!columns.some(c => !join(c) && c.name === TRANSIT_FIELD)) columns.push(search.createColumn({name:TRANSIT_FIELD,label:'Transit Status'}));
        HEADER_EDITS.forEach(config => {
            const field = config.searchField || config.field;
            if (!columns.some(c => !join(c) && c.name === field)) columns.push(search.createColumn({name:field,label:config.label}));
        });
        if (!columns.some(c => !join(c) && c.name === CONTAINER_TYPE_FIELD)) {
            columns.push(search.createColumn({name:CONTAINER_TYPE_FIELD,label:'Container Type'}));
        }
        if (!columns.some(c => join(c) === 'inboundshipmentitem' && c.name === QC_FIELD)) {
            columns.push(search.createColumn({name:QC_FIELD,join:'inboundShipmentItem',label:'QC Status'}));
        }
        if (!columns.some(c => join(c) === 'inboundshipmentitem' && c.name === ITEM_MEMO_FIELD)) {
            columns.push(search.createColumn({name:ITEM_MEMO_FIELD,join:'inboundShipmentItem',label:'Item Memo'}));
        }
        if (!columns.some(c => join(c) === 'inboundshipmentitem' && c.name === LABEL_INSTRUCTIONS_FIELD)) {
            columns.push(search.createColumn({name:LABEL_INSTRUCTIONS_FIELD,join:'inboundShipmentItem',label:'Label Instructions'}));
        }
        const productStatus = search.createColumn({name:'custitem_molisana_status',join:'item'});
        const purchaseMemo = columns.find(c => join(c) === 'item' && c.name === PURCHASE_MEMO_FIELD) ||
            search.createColumn({name:PURCHASE_MEMO_FIELD,join:'item'});
        const baseId = columns.find(c => !join(c) && c.name === 'internalid');
        const itemColumn = columns.find(c => !join(c) && c.name === 'item');
        if (!baseId || !itemColumn) throw Error('The search needs Internal Id and Item columns.');
        const lineColumn = columns.find(c => !join(c) && c.name === 'inboundshipmentitemid') || search.createColumn({name:'inboundshipmentitemid',label:'Items - Line Id'});
        if (!columns.includes(lineColumn)) columns.push(lineColumn);
        const locationColumn = columns.find(c => !join(c) && c.name === 'receivinglocation') || search.createColumn({name:'receivinglocation'});
        const unitColumn = columns.find(c => !join(c) && c.name === 'unit') || search.createColumn({name:'unit'});
        saved.columns = columns.concat([locationColumn, unitColumn, purchaseMemo, productStatus].filter(c => !columns.includes(c)));
        const shipmentStatus = filters.shipmentStatus === undefined ? 'inTransit' : text(filters.shipmentStatus);
        if (shipmentStatus && !SHIPMENT_STATUSES.some(status => status.id === shipmentStatus)) {
            throw Error('Invalid INBSHIP Status.');
        }
        const statusColumn = columns.find(c => !join(c) && c.name === 'status') || search.createColumn({name:'status'});
        if (!saved.columns.includes(statusColumn)) saved.columns = saved.columns.concat(statusColumn);
        const extra = shipmentStatus ? [search.createFilter({
            name:'status', operator:search.Operator.ANYOF, values:shipmentStatus
        })] : [];
        [['ibs', 'shipmentnumber'], ['container', 'custrecord157'], ['seal', SEAL_FIELD]].forEach(([key, field]) => {
            if (text(filters[key]).trim()) extra.push(search.createFilter({name: 'formulatext', formula: '{' + field + '}', operator: search.Operator.CONTAINS, values: text(filters[key]).trim()}));
        });
        if (filters.shipmentId) extra.push(search.createFilter({name: 'internalid', operator: search.Operator.ANYOF, values: validId(filters.shipmentId)}));
        // Override the status criterion for this list request only.
        saved.filters = saved.filters.filter(c => c.join || c.name !== 'status').concat(extra);
        const visible = columns.filter(c => c !== purchaseMemo && c !== lineColumn && !((!join(c) || join(c) === 'itemreceipt') && c.name === 'internalid') && !(!join(c) && c.name === 'custrecord_ds_receiving_location'));
        const meta = visible.map((c, i) => ({key: 'c' + i, name: c.name, join: join(c), label: !join(c) && c.name === SEAL_FIELD ? 'Seal Number' : c.name === QC_FIELD ? 'QC Status' : (!join(c) && SHIPMENT_FIELDS.find(config => config.field === c.name)?.label) || c.label || c.name,
            section: join(c) === 'inventorydetail' ? 'inventory' : (!join(c) && HEADER_FIELDS.includes(c.name) ? 'header' : 'item')}));
        const groups = new Map();
        const inventoryStates = new Map();
        const images = {};
        const links = {};
        log.debug({title: 'IBS item identity column', details: {name: lineColumn.name, join: lineColumn.join}});
        const pages = saved.runPaged({pageSize: 1000});
        pages.pageRanges.forEach(page => {
            if (runtime.getCurrentScript().getRemainingUsage() < 120) throw Error('The configured saved search returns too many results. Narrow its criteria and refresh.');
            pages.fetch({index: page.index}).data.forEach(result => {
                const shipmentId = text(result.getValue(baseId));
                const itemId = text(result.getValue(itemColumn));
                const lineId = validId(result.getValue(lineColumn));
                if (!itemId) throw Error('The search returned an empty Item value.');
                if (!groups.has(shipmentId)) {
                    const rawStatus = text(result.getValue(statusColumn));
                    let statusLabel = '';
                    if (!shipmentStatus) {
                        try { statusLabel = text(result.getText(statusColumn)); } catch (_) {}
                    }
                    const editable = shipmentStatus === 'inTransit' || (!shipmentStatus &&
                        [rawStatus, statusLabel].some(value => value.replace(/\s+/g, '').toLowerCase() === 'intransit'));
                    groups.set(shipmentId, {id:shipmentId, editable, canReceive:editable||shipmentStatus==='partiallyReceived'||(!shipmentStatus&&[rawStatus,statusLabel].some(x=>x.replace(/\s/g,'').toLowerCase()==='partiallyreceived')), cells:{}, lines:new Map()});
                }
                const shipment = groups.get(shipmentId);
                if (!shipment.lines.has(lineId)) shipment.lines.set(lineId, {id: lineId, itemId, cells: {}, hasDetail: false});
                const line = shipment.lines.get(lineId);
                const get = (name, joined) => {
                    const column = columns.find(c => c.name === name && join(c) === (joined || ''));
                    return column ? result.getValue(column) : '';
                };
                line.poId = text(get('purchaseorder'));
                line.purchaseMemo = text(result.getValue(purchaseMemo));
                const qcColumn = columns.find(c => c.name === QC_FIELD);
                const issueColumn = columns.find(c => c.name === 'custrecord_mi_open_issue');
                line.openIssueOriginal = text(issueColumn ? result.getValue(issueColumn) : '');
                line.qcOriginal = text(qcColumn ? result.getValue(qcColumn) : '');
                const issue = text(issueColumn ? result.getText(issueColumn) || result.getValue(issueColumn) : '').trim();
                line.qcInitial = qcColumn ? qcDefault(line.qcOriginal, issue, result.getValue(productStatus)) : '';
                line.qcEnabled = !!qcColumn;
                line.qcFromIssue = issue.toLowerCase()==='label';
                const inventoryKey = shipmentId + ':' + lineId;
                if (!inventoryStates.has(inventoryKey)) inventoryStates.set(inventoryKey, {expected:number(get('quantityexpected')), received:number(get('quantityreceived')),
                    locationId:text(result.getValue(locationColumn)), location:text(result.getText(locationColumn) || ''),
                    unit:text(result.getValue(unitColumn)), inventory:{id:text(get('internalid','inventorydetail')),rows:[]}});
                line.stored = inventoryStates.get(inventoryKey);
                const qty = get('quantity','inventorydetail');
                if (qty !== '' && qty != null && Number(qty) !== 0) {
                    const lotColumn = columns.find(c => c.name === 'inventorynumber' && join(c) === 'inventorydetail');
                    const expiry = get('expirationdate','inventorydetail');
                    const row = {number:text(lotColumn ? result.getText(lotColumn) || result.getValue(lotColumn) : ''),
                        status:text(get('status','inventorydetail')),
                        expiry:expiry ? isoDate(format.parse({value:text(expiry),type:format.Type.DATE})) : '', quantity:Number(qty)};
                    if (!line.stored.inventory.rows.some(r => JSON.stringify(r) === JSON.stringify(row))) line.stored.inventory.rows.push(row);
                }
                visible.forEach((column, i) => {
                    const m = meta[i];
                    const value = result.getValue(column);
                    let label;
                    try { label = result.getText(column); } catch (_) { label = ''; }
                    const cell = {value: text(value), text: text(label || value)};
                    if (!m.join && (['custrecord_port_eta','expectedshippingdate'].includes(m.name) || SHIPMENT_FIELDS.some(config => config.date && config.field === m.name)) && value) {
                        cell.isoDate = isoDate(format.parse({value:text(value),type:format.Type.DATE}));
                    }
                    if (m.section === 'inventory') {
                        if (m.name === 'internalid' && value) line.hasDetail = true;
                        return;
                    }
                    const cells = m.section === 'header' ? shipment.cells : line.cells;
                    if (!cells[m.key]) cells[m.key] = [];
                    if (cells[m.key].some(c => c.value === cell.value)) return;
                    let type = '';
                    if (!m.join && ['internalid', 'shipmentnumber'].includes(m.name)) type = 'inboundshipment';
                    if (!m.join && m.name === 'item') type = 'inventoryitem';
                    if (!m.join && m.name === 'vendor') type = 'vendor';
                    if (m.join === 'itemreceipt') type = 'itemreceipt';
                    if (type) {
                        let id = value;
                        if (type === 'inboundshipment') id = shipmentId;
                        if (type === 'itemreceipt') {
                            const idColumn = columns.find(c => join(c) === 'itemreceipt' && c.name === 'internalid');
                            id = idColumn ? result.getValue(idColumn) : '';
                        }
                        if (id) {
                            const linkKey = type + ':' + id;
                            if (!links[linkKey]) links[linkKey] = url.resolveRecord({recordType: type, recordId: id, isEditMode: false});
                            cell.url = links[linkKey];
                        }
                    }
                    if (['custrecord_conatiner_images', 'custitem_atlas_item_image'].includes(m.name)) {
                        const imageKey = text(value || label);
                        if (!(imageKey in images)) images[imageKey] = imageUrl(value, label);
                        cell.image = images[imageKey];
                        cell.isImage = true;
                    }
                    cells[m.key].push(cell);
                });
            });
        });
        const shipments = Array.from(groups.values()).map(s => Object.assign({}, s, {lines: Array.from(s.lines.values())}));
        addPalletTotals(shipments, meta);
        preloadDetails(shipments, meta);
        log.debug({title: 'IBS search loaded', details: {searchId, resultRows: pages.count, shipments: shipments.length}});
        return {columns: meta, shipments, locations: options('location', [['isinactive','is','F']], 'name')};
    }

    // Count each shipment item state once; joined search rows can repeat its pallet quantity.
    function addPalletTotals(shipments, columns) {
        const palletColumn = columns.find(c => c.section === 'item' &&
            text(c.label).trim().replace(/\s+/g, ' ').toLowerCase() === 'qty pallets expected');
        const memoIndex = columns.findIndex(c => c.section === 'header' && !c.join && c.name === 'memo');
        columns.splice(memoIndex >= 0 ? memoIndex : columns.length, 0,
            {key:'totalPallets',name:'totalPallets',join:'',label:'Total Pallets',section:'header'});
        shipments.forEach(shipment => {
            const seen = new Set();
            let total = 0;
            shipment.lines.forEach(line => {
                if (!palletColumn || seen.has(line.stored)) return;
                seen.add(line.stored);
                const cell = (line.cells[palletColumn.key] || [])[0];
                const value = Number(text(cell && cell.value).replace(/,/g, '').trim());
                if (Number.isFinite(value)) total += value;
            });
            const value = palletColumn ? text(Number(total.toFixed(8))) : '';
            shipment.cells.totalPallets = [{value, text:palletColumn ? value : 'Unavailable'}];
        });
    }

    function qcDefault(existing, issue, productStatus) {
        if (text(existing)) return text(existing);
        if (text(issue).trim().toLowerCase() === 'label') return '2';
        const id = Number(productStatus);
        if ([5,6].includes(id)) return '2';
        if ([2,3,4,15].includes(id)) return '7';
        return [1,7,8,9,10,11,12,13].includes(id) ? '6' : '';
    }

    // Prepare popup data once, from the main search, before returning the page data.
    function preloadDetails(shipments, columns) {
        const rulesByItem = {}, unitsByItem = {}, binsByLocation = {};
        let statuses;
        const readOnlyRules = {lot:false,serial:false,bins:false,statuses:runtime.isFeatureInEffect({feature:'INVENTORYSTATUS'})};
        const itemColumn = columns.find(c => !c.join && c.name === 'item');
        shipments.forEach(shipment => shipment.lines.forEach(line => {
            const state = line.stored;
            const canEdit = shipment.editable;
            if (canEdit && !rulesByItem[line.itemId]) rulesByItem[line.itemId] = itemRules(line.itemId);
            const rules = canEdit ? rulesByItem[line.itemId] : readOnlyRules;
            const unitKey = line.itemId + ':' + state.unit;
            if (canEdit && !unitsByItem[unitKey]) unitsByItem[unitKey] = unitInfo(line.itemId, state.unit);
            const units = canEdit ? unitsByItem[unitKey] : {rate:1,name:'shipment units'};
            if (rules.bins && state.locationId && !binsByLocation[state.locationId]) {
                binsByLocation[state.locationId] = options('bin', [['location','anyof',state.locationId], 'AND', ['inactive','is','F']], 'binnumber');
            }
            if (rules.statuses && !statuses) statuses = options('inventorystatus', [['isinactive','is','F']], 'name');
            const expected = state.expected * units.rate, received = state.received * units.rate;
            line.detail = Object.assign({}, state, {shipmentId:shipment.id,lineId:line.id,itemId:line.itemId,poId:line.poId,expected,received,units,rules,
                bins:binsByLocation[state.locationId] || [],statuses:rules.statuses ? statuses : [],
                item:line.cells[itemColumn.key][0].text,max:Math.max(0,expected-received),
                columns:columns.filter(c => c.section === 'inventory'),snapshot:snapshot(state)});
            delete line.stored;
        }));
    }

function snapshot(state) {
    const rows = state.inventory.rows.map(r => JSON.stringify({
        number: text(r.number),
        status: text(r.status),
        expiry: text(r.expiry),
        quantity: Number(r.quantity)
    })).sort();

    return JSON.stringify({
        expected: state.expected,
        received: state.received,
        locationId: state.locationId,
        rows
    });
}

    // function imageUrl(value, label) {
    //     for (const candidate of [value, label]) {
    //         let source = text(candidate).trim().replace(/&amp;/gi, '&');
    //         if (!source) continue;
    //         const attribute = source.match(/(?:src|href)\s*=\s*["']([^"']+)["']/i);
    //         if (attribute) source = attribute[1];
    //         const mediaId = source.match(/[?&]id=(\d+)/i);
    //         const fileId = /^\d+$/.test(source) ? source : (mediaId ? mediaId[1] : '');
    //         if (fileId) {
    //             try { return file.load({id: fileId}).url; }
    //             catch (error) { log.debug({title: 'Image file lookup failed', details: {fileId, message: error.message}}); }
    //         }
    //         if (/^(https?:\/\/|\/(?!\/))/i.test(source) && !/[<>"'\r\n]/.test(source)) return source;
    //     }
    //     return '';
    // }

  function imageUrl(value, label) {
    for (const candidate of [value, label]) {
        let source = text(candidate).trim().replace(/&amp;/gi, '&');
        if (!source) continue;

        // Extract the URL if the search returns an HTML image or link.
        const attribute = source.match(/(?:src|href)\s*=\s*["']([^"']+)["']/i);
        if (attribute) source = attribute[1];

        // Use the URL directly, without loading the file.
        if (/^(https?:\/\/|\/(?!\/))/i.test(source) &&
            !/[<>"'\r\n]/.test(source)) {
            return source;
        }
    }

    return '';
}

    function validId(value) {
        if (!/^\d+$/.test(text(value))) throw Error('Invalid record or line ID.');
        return text(value);
    }

    // Search inboundshipmentitemid corresponds to items.id, not the item or PO line key.
    function findLine(shipment, lineId, inventoryId, poId) {
        if (!lineMaps.has(shipment)) {
            const map = new Map();
            for (let line = 0; line < shipment.getLineCount({sublistId:'items'}); line++) {
                const id = text(shipment.getSublistValue({sublistId:'items',fieldId:'id',line}));
                if (!id) continue;
                if (map.has(id)) throw Error('Duplicate inbound shipment line ID. Refresh the page.');
                map.set(id, line);
            }
            lineMaps.set(shipment, map);
        }
        const index = lineMaps.get(shipment).get(text(lineId));
        if (index === undefined) throw Error('The line is no longer on this shipment. Refresh the page.');
        if (poId && text(shipment.getSublistValue({sublistId:'items',fieldId:'purchaseorder',line:index})) !== text(poId)) {
            throw Error('The shipment line PO changed. Refresh the page.');
        }
        return index;
    }

    function itemScope(shipmentId, itemId, poId, lineId) {
        const searchId = runtime.getCurrentScript().getParameter({name: PARAM});
        if (!searchId) throw Error('Set the deployment parameter ' + PARAM + '.');
        const saved = search.load({id: searchId});
        const inventoryColumns = saved.columns.filter(c => join(c) === 'inventorydetail').map(c => ({name:c.name,label:c.label || c.name}));
        const itemColumn = search.createColumn({name:'item'});
        const lineColumn = search.createColumn({name:'inboundshipmentitemid'});
        saved.columns = [itemColumn, lineColumn];
        saved.filters = saved.filters.concat([
            search.createFilter({name:'internalid',operator:search.Operator.ANYOF,values:shipmentId}),
            search.createFilter({name:'item',operator:search.Operator.ANYOF,values:itemId})]);
        if (poId) saved.filters = saved.filters.concat(search.createFilter({name:'purchaseorder',operator:search.Operator.ANYOF,values:poId}));
        let match;
        const pages = saved.runPaged({pageSize:1000});
        for (const page of pages.pageRanges) {
            match = pages.fetch({index:page.index}).data.find(row => text(row.getValue(lineColumn)) === lineId);
            if (match) break;
        }
        if (!match) throw Error('This shipment line is no longer included in the configured search.');
        return {item:text(match.getText(itemColumn) || match.getValue(itemColumn)), columns:inventoryColumns};
    }

    function isoDate(value) {
        if (!value) return '';
        if (!(value instanceof Date) || isNaN(value.getTime())) throw Error('Unexpected inventory expiration date.');
        return value.getFullYear() + '-' + String(value.getMonth() + 1).padStart(2, '0') + '-' + String(value.getDate()).padStart(2, '0');
    }

    function parseDate(value, label = 'expiration date') {
        if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) throw Error('Enter a valid ' + label + '.');
        const parts = value.split('-').map(Number);
        const date = new Date(parts[0], parts[1] - 1, parts[2]);
        if (isoDate(date) !== value) throw Error('Enter a valid ' + label + '.');
        return date;
    }

    function readAssignments(shipment, line) {
        if (!shipment.hasSublistSubrecord({sublistId: 'items', fieldId: 'inventorydetail', line})) return {id: '', rows: []};
        const detail = shipment.getSublistSubrecord({sublistId: 'items', fieldId: 'inventorydetail', line});
        const fields = detail.getSublistFields({sublistId: 'inventoryassignment'});
        const rows = [];
        for (let index = 0; index < detail.getLineCount({sublistId: 'inventoryassignment'}); index++) {
            const value = field => fields.includes(field) ? detail.getSublistValue({sublistId: 'inventoryassignment', fieldId: field, line: index}) : '';
            const label = field => {
                if (!fields.includes(field)) return '';
                return text(detail.getSublistText({sublistId: 'inventoryassignment', fieldId: field, line: index}));
            };
            rows.push({number: text(label('receiptinventorynumber') || label('issueinventorynumber') || value('receiptinventorynumber')),
                status: text(value('inventorystatus')),
                expiry: isoDate(value('expirationdate')), quantity: number(value('quantity'))});
        }
        return {id: text(shipment.getSublistValue({sublistId: 'items', fieldId: 'inventorydetail', line})), rows};
    }

    function lineState(shipment, line) {
        const value = fieldId => shipment.getSublistValue({sublistId: 'items', fieldId, line});
        return {expected: number(value('quantityexpected')), received: number(value('quantityreceived')),
            locationId: text(value('receivinglocation')), unit: text(value('unit')),
            purchaseOrder: text(value('purchaseorder')), shipmentItem: text(value('shipmentitem')),
            inventory: readAssignments(shipment, line)};
    }

    function options(type, filters, nameField) {
        const values = [];
        const list = search.create({type, filters, columns: ['internalid', nameField]}).runPaged({pageSize: 1000});
        list.pageRanges.forEach(p => list.fetch({index: p.index}).data.forEach(r => values.push({id: text(r.getValue('internalid')), name: text(r.getValue(nameField))})));
        return values;
    }

function itemRules(itemId) {
    const item = search.lookupFields({
        type: search.Type.ITEM,
        id: itemId,
        columns: ['islotitem', 'isserialitem']
    });
    return {
        lot: yes(item.islotitem),
        serial: yes(item.isserialitem),
        bins: false,
        statuses: runtime.isFeatureInEffect({feature: 'INVENTORYSTATUS'})
    };
}

    function unitInfo(itemId, unitId) {
        if (!runtime.isFeatureInEffect({feature: 'MULTIPLEUNITS'}) || !unitId) return {rate: 1, name: ''};
        const item = search.lookupFields({type: search.Type.ITEM, id: itemId, columns: ['unitstype']});
        const typeId = item.unitstype && item.unitstype[0] && item.unitstype[0].value;
        if (!typeId) throw Error('Cannot resolve the item units type.');
        const units = record.load({type: 'unitstype', id: typeId});
        let rate = 0, name = '';
        for (let line = 0; line < units.getLineCount({sublistId: 'uom'}); line++) {
            const get = fieldId => units.getSublistValue({sublistId: 'uom', fieldId, line});
            if (text(get('internalid')) === unitId) rate = Number(get('conversionrate'));
            if (yes(get('baseunit'))) name = text(get('unitname'));
        }
        if (!Number.isFinite(rate) || rate <= 0) throw Error('Cannot resolve the shipment line unit conversion.');
        return {rate, name};
    }

    function getDetail(params, loadedShipment) {
        const shipmentId = validId(params.shipmentId);
        const lineId = validId(params.lineId);
        const itemId = validId(params.itemId);
        const scope = itemScope(shipmentId, itemId, params.poId, lineId);
        const shipment = loadedShipment || record.load({type: 'inboundshipment', id: shipmentId});
        const index = findLine(shipment, lineId, params.inventoryId, params.poId);
        const state = lineState(shipment, index);
        const rules = itemRules(itemId);
        const units = unitInfo(itemId, state.unit);
        const expected = state.expected * units.rate, received = state.received * units.rate;
        const bins = rules.bins && state.locationId ? options('bin', [['location','anyof',state.locationId], 'AND', ['inactive','is','F']], 'binnumber') : [];
        const statuses = rules.statuses ? options('inventorystatus', [['isinactive','is','F']], 'name') : [];
        return Object.assign({}, state, {shipmentId, lineId, expected, received, units, rules, bins, statuses, snapshot: snapshot(state),
            location: state.locationId
    ? text(search.lookupFields({
        type: 'location',
        id: state.locationId,
        columns: ['name']
    }).name)
    : '',
            item: scope.item,
            max: Math.max(0, expected - received), columns: scope.columns});
    }

    // Recheck current quantities and assignments before saving the IBS record.
    // NetSuite may omit inventorystatus on loaded IBS assignments.
    function reuseSavedStatuses(rows, savedRows) {
        const key = r => JSON.stringify([text(r.number).trim(), text(r.expiry), Number(r.quantity)]);
        const matches = new Map(), counts = new Map();
        for (const r of savedRows) {
            const k = key(r);
            matches.set(k, matches.has(k) ? '' : text(r.status));
        }
        for (const r of rows) counts.set(key(r), (counts.get(key(r)) || 0) + 1);
        for (const r of rows) {
            const k = key(r);
            if (!r.status && counts.get(k) === 1 && matches.get(k)) r.status = matches.get(k);
        }
    }

    function validateRows(rows, detail) {
        if (!Array.isArray(rows)) throw Error('Invalid inventory detail rows.');
        let total = 0;
        const serials = new Set();
        rows.forEach((row, index) => {
            const prefix = 'Row ' + (index + 1) + ': ';
            row.quantity = Number(row.quantity);
            row.number = text(row.number).trim();
            if (!Number.isFinite(row.quantity) || row.quantity <= 0) throw Error(prefix + 'quantity must be greater than zero.');
            if ((detail.rules.lot || detail.rules.serial) && !row.number) throw Error(prefix + 'enter a lot/serial number.');
            if (detail.rules.serial) {
                if (row.quantity !== 1) throw Error(prefix + 'serial quantity must be 1.');
                if (serials.has(row.number.toLowerCase())) throw Error(prefix + 'duplicate serial number.');
                serials.add(row.number.toLowerCase());
            }
            
            if (row.status && !detail.statuses.some(s => s.id === text(row.status))) throw Error(prefix + 'select an active inventory status.');
            
            if (detail.rules.statuses && !row.status) throw Error(prefix + 'select a status.');
            if (row.expiry && !detail.rules.lot) throw Error(prefix + 'expiration dates apply to lot items.');
            if (row.expiry) parseDate(row.expiry);
            total += row.quantity;
        });
        if (total - detail.max > EPSILON) throw Error('Inventory detail total ' + total + ' exceeds Qty Expected minus Qty Received (' + detail.max + ').');
        return total;
    }

    function currentSearchState(shipmentId, poId, itemId, inventoryId, lineId) {
        const saved = search.load({id:runtime.getCurrentScript().getParameter({name:PARAM})});
        saved.columns = saved.columns.filter(c => !(join(c) === 'inboundshipmentitem' && ['internalid','id'].includes(c.name)));
        if (!saved.columns.some(c => !join(c) && c.name === 'inboundshipmentitemid')) saved.columns = saved.columns.concat(search.createColumn({name:'inboundshipmentitemid'}));
        const location = saved.columns.find(c => !join(c) && c.name === 'receivinglocation') || search.createColumn({name:'receivinglocation'});
        if (!saved.columns.includes(location)) saved.columns = saved.columns.concat(location);
        saved.filters = saved.filters.concat([
            search.createFilter({name:'internalid',operator:search.Operator.ANYOF,values:shipmentId}),
            search.createFilter({name:'purchaseorder',operator:search.Operator.ANYOF,values:poId}),
            search.createFilter({name:'item',operator:search.Operator.ANYOF,values:itemId})]);
        const results = saved.run();
        let state;
        for (let start = 0; ; start += 1000) {
            const batch = results.getRange({start,end:start+1000});
            batch.forEach(result => {
                const get = (name, joined) => {
                    const column = saved.columns.find(c => c.name === name && join(c) === (joined || ''));
                    return column ? result.getValue(column) : '';
                };
                if (text(get('inboundshipmentitemid')) !== lineId || text(get('internalid','inventorydetail')) !== inventoryId) return;
                if (!state) state = {expected:number(get('quantityexpected')),received:number(get('quantityreceived')),
                    locationId:text(result.getValue(location)),inventory:{rows:[]}};
                const qty = get('quantity','inventorydetail');
                if (qty === '' || qty == null || Number(qty) === 0) return;
                const lotColumn = saved.columns.find(c => c.name === 'inventorynumber' && join(c) === 'inventorydetail');
                const expiry = get('expirationdate','inventorydetail');
                const row = {number:text(lotColumn ? result.getText(lotColumn) || result.getValue(lotColumn) : ''),
                    bin:text(get('binnumber','inventorydetail')),status:text(get('status','inventorydetail')),
                    expiry:expiry ? isoDate(format.parse({value:text(expiry),type:format.Type.DATE})) : '',quantity:Number(qty)};
                if (!state.inventory.rows.some(r => JSON.stringify(r) === JSON.stringify(row))) state.inventory.rows.push(row);
            });
            if (batch.length < 1000) break;
        }
        if (!state) throw Error('The shipment item or inventory detail changed. Refresh the page before submitting.');
        return state;
    }

    function writeAssignments(shipment, index, rows, detail) {
        if (!rows.length) {
            if (shipment.hasSublistSubrecord({sublistId:'items',fieldId:'inventorydetail',line:index})) {
                shipment.removeSublistSubrecord({sublistId:'items',fieldId:'inventorydetail',line:index});
            }
            return;
        }
const identity = row => JSON.stringify([
    text(row.number),
    text(row.status),
    text(row.expiry)
]);
        const pending = rows.slice();
        const retained = [];
        const removed = [];
        detail.inventory.rows.forEach((old, line) => {
            const match = pending.findIndex(row => identity(row) === identity(old));
            if (match < 0) removed.push(line);
            else retained.push({old,row:pending.splice(match,1)[0]});
        });
        const subrecord = shipment.getSublistSubrecord({sublistId:'items',fieldId:'inventorydetail',line:index});
        removed.reverse().forEach(line => subrecord.removeLine({sublistId:'inventoryassignment',line}));
        retained.forEach(({old,row}, line) => {
            if (Number(old.quantity) !== Number(row.quantity)) subrecord.setSublistValue({sublistId:'inventoryassignment',fieldId:'quantity',line,value:Number(row.quantity)});
        });
        pending.forEach((row, offset) => {
            const line = retained.length + offset;
            const set = (fieldId,value) => subrecord.setSublistValue({sublistId:'inventoryassignment',fieldId,line,value});
            if (detail.rules.lot || detail.rules.serial) set('receiptinventorynumber',row.number);
            if (row.expiry) set('expirationdate',parseDate(row.expiry));
            
            if (detail.rules.statuses) set('inventorystatus',Number(row.status));
            set('quantity',Number(row.quantity));
        });
    }

    function receiptNumbers(id) {
        const cols=['internalid','tranid'].map(name=>search.createColumn({name,join:'itemReceipt'}));
        const numbers={};
        search.create({type:'inboundshipment',filters:[['internalid','anyof',id]],columns:cols}).run().each(row=>{
            const key=text(row.getValue(cols[0]));
            if(key) numbers[key]=text(row.getValue(cols[1]))||('#'+key);
            return true;
        });
        return numbers;
    }

    // The bulk record defaults statuses to Good. Use the saved IBS inventoryDetail
    // join, since the IBS subrecord can omit inventorystatus even when populated.
    function savedReceiptLines(id){
        const cols=['inboundshipmentitemid','receivinglocation','item','purchaseorder'].map(name=>search.createColumn({name}))
            .concat(['inventorynumber','quantity','status','expirationdate'].map(name=>search.createColumn({name,join:'inventoryDetail'})));
        const source=new Map();
        let count=0;
        search.create({type:'inboundshipment',filters:[['internalid','anyof',id]],columns:cols}).run().each(result=>{
            if(++count>=4000)throw Error('Too many inventory assignments to verify safely.');
            const get=i=>text(result.getValue(cols[i]));
            const key=get(0);
            if(!source.has(key))source.set(key,{location:get(1),item:get(2),po:get(3),lots:[]});
            const line=source.get(key);
            if(line.location!==get(1)||line.item!==get(2)||line.po!==get(3))throw Error('Conflicting shipment data on line '+key);
            if(Number(get(5))!==0)line.lots.push({lot:text(result.getText(cols[4])||get(4)),qty:Number(get(5)),status:get(6),
                expiry:get(7)?isoDate(format.parse({value:get(7),type:format.Type.DATE})):''});
            return true;
        });
        return source;
    }

    function alignReceiptLots(row,saved){
        if(!saved||!saved.location||saved.location!==row.ids[2])return 'Receiving location differs from the shipment';
        if(saved.item!==row.ids[0]||saved.po!==row.ids[1])return 'Item or PO differs from the shipment';
        const pending=saved.lots.slice();
        if(!pending.length||pending.length!==row.lots.length)return 'Check saved lot assignments and statuses';
        for(const a of row.lots){
            const matches=pending.filter(b=>a.lot===b.lot&&a.expiry===b.expiry&&Math.abs(a.qty-b.qty)<=EPSILON);
            if(!matches.length||matches.some(b=>b.status!==matches[0].status))return 'Missing or ambiguous lot assignment for '+a.lot;
            const match=matches[0];
            if(!/^[1-9]\d*$/.test(match.status))return 'Missing inventory status for '+a.lot;
            a.status=match.status;
            pending.splice(pending.indexOf(match),1);
        }
        return '';
    }

    // The receiving subrecord can repeat every saved split of a lot.
    // Only collapse a uniform expansion of the complete, balanced IBS line.
    function reconcileSplits(row,saved,d){
        if(!saved || !saved.lots.length || row.lots.length<=saved.lots.length)return;
        const factor=row.lots.length/saved.lots.length;
        if(!Number.isInteger(factor) || row.lots.some(a=>a.bin))return;
        const total=saved.lots.reduce((n,a)=>n+a.qty,0);
        if(!Number.isFinite(total)||Math.abs(total-row.remaining*row.rate)>EPSILON)return;
        const key=a=>JSON.stringify([a.lot,a.expiry,a.qty]);
        const expected=new Map(), seen=new Map(), keep=[], extra=[];
        for(const a of saved.lots)expected.set(key(a),(expected.get(key(a))||0)+1);
        row.lots.forEach((a,i)=>{
            const k=key(a),n=(seen.get(k)||0)+1;
            seen.set(k,n);
            if(n<=expected.get(k))keep.push(a);
            else extra.push(i);
        });
        for(const [k,n] of expected)if(seen.get(k)!==n*factor)return;
        if(alignReceiptLots({ids:row.ids,lots:keep},saved))return;
        for(const line of extra.reverse())d.removeLine({sublistId:'inventoryassignment',line});
        row.lots=keep;
    }

    function routeReceipt(row,cache){
        const loc=row.ids[2],item=row.ids[0];
        const warehouse=row.location.split(':').pop().trim();
        if(!['18 Wheels Dry','18 Wheels Cold','Signet W61','Signet Complex'].includes(warehouse))
            return 'No bin rule for '+row.location;
        if(!cache[loc]){
            const bins=options('bin',[['location','anyof',loc],'AND',['inactive','is','F']],'binnumber');
            cache[loc]={bins,preferred:{}};
        }
        const {bins,preferred}=cache[loc];
        for(const a of row.lots){
            const native={'1':'1','3':'8','4':'4','5':'5','6':'6','7':'7','8':'1'}[a.status];
            if(!native)return 'Unsupported inventory status for '+a.lot;
            let bin;
            if(warehouse==='Signet Complex' && native==='1'){
                if(!preferred[item]){
                    const hit=search.create({type:'item',filters:[['internalid','anyof',item]],columns:['internalid']}).run().getRange({start:0,end:1})[0];
                    if(!hit)return 'Item unavailable for bin lookup';
                    const rec=record.load({type:hit.recordType,id:item,isDynamic:false});
                    const sublistId='binnumber',ids=new Set();
                    for(let line=0;line<rec.getLineCount({sublistId});line++){
                        const get=fieldId=>rec.getSublistValue({sublistId,line,fieldId});
                        if(yes(get('preferredbin')))ids.add(text(get('binnumber')));
                    }
                    const matches=bins.filter(b=>ids.has(b.id));
                    if(matches.length!==1)return 'Check preferred bin for '+row.item+' at Signet Complex';
                    preferred[item]=matches[0];
                }
                bin=preferred[item];
            }else{
                const name=warehouse.startsWith('18 Wheels')?warehouse:native==='1'?'61-Signet':'Ambient Deviation';
                const matches=bins.filter(b=>b.name===name);
                if(matches.length!==1)return 'Check bin '+name+' at '+warehouse;
                bin=matches[0];
            }
            a.status=native; a.bin=bin.id;
        }
        return '';
    }

    function applyReceiptStatuses(d,lots){
        const sublistId='inventoryassignment';
        lots.forEach((a,line)=>{
            const current=()=>text(d.getSublistValue({sublistId,line,fieldId:'inventorystatus'}));
            const bin=()=>text(d.getSublistValue({sublistId,line,fieldId:'binnumber'}));
            if(current()===a.status && bin()===a.bin)return;
            d.selectLine({sublistId,line});
            if(bin()!==a.bin)d.setCurrentSublistValue({sublistId,fieldId:'binnumber',value:Number(a.bin)});
            d.setCurrentSublistValue({sublistId,fieldId:'inventorystatus',value:Number(a.status)});
            d.commitLine({sublistId});
            if(current()!==a.status)throw Error('Unable to apply the shipment status for '+a.lot);
        });
    }

    function prepareReceipt(id) {
        const saved=savedReceiptLines(id), routing={};
        const scope=search.load({id:runtime.getCurrentScript().getParameter({name:PARAM})});
        scope.filters=scope.filters.filter(c=>c.join||c.name!=='status').concat([
            search.createFilter({name:'internalid',operator:search.Operator.ANYOF,values:id}),
            search.createFilter({name:'status',operator:search.Operator.ANYOF,values:['inTransit','partiallyReceived']})
        ]);
        const cols=['inboundshipmentitemid','custrecord157'].map(name=>search.createColumn({name}));
        scope.columns=cols;
        const allowed=new Set();
        let container='';
        scope.run().each(row=>{
            allowed.add(text(row.getValue(cols[0])));
            container=text(row.getValue(cols[1]));
            return true;
        });
        if(!allowed.size) throw Error('Shipment unavailable for receiving. Refresh the list.');
        const r=record.load({type:record.Type.RECEIVE_INBOUND_SHIPMENT,id,isDynamic:true});
        const sublistId='receiveitems', lines=[];
        const plan={id,container,shipment:text(r.getValue({fieldId:'inboundshipmentnumber'})),
            date:format.format({value:r.getValue({fieldId:'trandate'}),type:format.Type.DATE}),lines};
        const count=r.getLineCount({sublistId});
        function assignments() {
            const d=r.getCurrentSublistSubrecord({sublistId,fieldId:'inventorydetail'});
            const rows=[];
            for(let j=0;j<d.getLineCount({sublistId:'inventoryassignment'});j++){
                const get=fieldId=>d.getSublistValue({sublistId:'inventoryassignment',line:j,fieldId});
                const qty=Number(get('quantity'));
                if(!(qty>0 && Number.isFinite(qty)))throw Error('Check the saved inventory assignment quantities.');
                rows.push({lot:text(get('receiptinventorynumber')),qty,status:text(get('inventorystatus')),
                    bin:text(get('binnumber')),expiry:isoDate(get('expirationdate'))});
            }
            return rows;
        }
        for(let line=0;line<count;line++){
            const get=fieldId=>r.getSublistValue({sublistId,line,fieldId});
            const label=fieldId=>text(r.getSublistText({sublistId,line,fieldId})||get(fieldId));
            const key=text(get('id')), remaining=Number(get('quantityremaining')),rate=Number(get('unitrate'));
            if(!allowed.has(key))throw Error('The receipt contains lines outside this view. Refresh the shipment.');
            const row={key,item:label('item'),po:label('purchaseorder'),location:label('receivinglocation'),
                unit:label('unit'),rate,remaining,received:Number(get('quantityreceived')),qty:0,lots:[],
                ids:['item','purchaseorder','receivinglocation','unit'].map(k=>text(get(k)))};
            lines.push(row);
            if(!Number.isFinite(remaining)||remaining<0)throw Error('Check the remaining quantity for '+row.item);
            const required=yes(get('inventorydetailreq'))||yes(get('isnumbered'));
            if(remaining>0 && yes(get('inventorydetailset'))){
                r.selectLine({sublistId,line});
                row.lots=assignments();
                if(!(rate>0))throw Error('Check the unit conversion for '+row.item);
                reconcileSplits(row,saved.get(key),r.getCurrentSublistSubrecord({sublistId,fieldId:'inventorydetail'}));
                const base=row.lots.reduce((n,a)=>n+a.qty,0);
                row.assigned=base/rate;
                if(Math.abs(remaining*rate-base)>EPSILON)row.problem='Assigned '+Number(row.assigned.toFixed(8))+' of '+remaining;
                if(yes(get('isnumbered'))&&row.lots.some(x=>!x.lot))row.problem='Missing lot or serial number';
            }else if(remaining>0 && required)row.problem='Missing inventory detail';
            if(remaining>0 && !row.location)row.problem='Missing receiving location';
            if(remaining>0 && !row.problem){
                row.problem=alignReceiptLots(row,saved.get(key));
                if(!row.problem){
                    row.originalLots=row.lots.map(a=>({...a}));
                    row.problem=routeReceipt(row,routing);
                    row.binNames=row.lots.map(a=>routing[row.ids[2]]?.bins.find(b=>b.id===a.bin)?.name||'');
                    if(!row.problem)row.qty=remaining;
                }
            }
        }
        plan.ready=lines.some(x=>x.qty>0)&&!lines.some(x=>x.problem);
        if(!plan.ready)return {r,plan};
        lines.forEach((row,line)=>{
            const get=fieldId=>r.getSublistValue({sublistId,line,fieldId});
            if(row.qty || yes(get('receiveitem'))){
                r.selectLine({sublistId,line});
                r.setCurrentSublistValue({sublistId,fieldId:'receiveitem',value:row.qty>0});
                if(row.qty){
                    r.setCurrentSublistValue({sublistId,fieldId:'quantitytobereceived',value:row.qty});
                    const detail=r.getCurrentSublistSubrecord({sublistId,fieldId:'inventorydetail'});
                    const current={...row,lots:assignments()};
                    reconcileSplits(current,saved.get(row.key),detail);
                    applyReceiptStatuses(detail,row.lots);
                    if(JSON.stringify(assignments())!==JSON.stringify(row.lots))
                        throw Error('Inventory detail changed for '+row.item+'. Review before receiving.');
                }
                r.commitLine({sublistId});
            }
        });
        lines.forEach((row,line)=>{
            const get=fieldId=>r.getSublistValue({sublistId,line,fieldId});
            if(text(get('id'))!==row.key || yes(get('receiveitem'))!==(row.qty>0) ||
                (row.qty && Number(get('quantitytobereceived'))!==row.qty))
                throw Error('NetSuite could not validate the receipt for '+row.item);
        });
        function verifyReceipt(){
            lines.forEach((row,line)=>{
                if(!row.qty)return;
                const get=fieldId=>text(r.getSublistValue({sublistId,line,fieldId}));
                if(get('id')!==row.key||get('receivinglocation')!==row.ids[2]||get('item')!==row.ids[0]||get('purchaseorder')!==row.ids[1])
                    throw Error('Receiving location or line changed for '+row.item);
                r.selectLine({sublistId,line});
                if(JSON.stringify(assignments())!==JSON.stringify(row.lots))
                    throw Error('NetSuite changed the inventory assignments for '+row.item);

            });
        }
        verifyReceipt();
        return {r,plan,verifyReceipt};
    }

    function receiveShipment(action,p,session){
        const id=validId(p.shipmentId), actor=session.userId;
        if(!session.external && String(runtime.getCurrentUser().role)!=='3'){
            const employee=search.lookupFields({type:search.Type.EMPLOYEE,id:actor,columns:['isinactive','custentity_external_portal_access']});
            if(yes(employee.isinactive)||!(employee.custentity_external_portal_access||[]).some(x=>String(x.value)==='9'))
                throw Error('Admin access is required to receive shipments.');
        }
        const store=cache.getCache({name:'mi_ibs_receiving_v1',scope:cache.Scope.PRIVATE});
        const key='preview_'+id+'_'+actor+'_'+(session.ts||'internal'), lock='posting_'+id;
        if(store.get({key:lock}))throw Error('Receiving was recently submitted. Check the shipment and related receipts before continuing.');
        const {r,plan,verifyReceipt}=prepareReceipt(id);
        const hash=crypto.createHash({algorithm:crypto.HashAlg.SHA256});
        hash.update({input:JSON.stringify(plan)});
        const digest=hash.digest({outputEncoding:encode.Encoding.HEX});
        if(action==='previewReceipt'){
            const token=Date.now()+'_'+digest;
            store.put({key,value:token,ttl:300});
            return {plan,token};
        }
        if(action!=='confirmReceipt'||!plan.ready||!p.token||p.token!==store.get({key})||
           p.token.split('_')[1]!==digest||Date.now()-Number(p.token.split('_')[0])>300000)
            throw Error('Receipt preview changed or expired. Close and review again.');
        const before=receiptNumbers(id);
        if(store.get({key:lock})||store.get({key})!==p.token)throw Error('Check the shipment for an existing receipt.');
        const fresh=savedReceiptLines(id);
        for(const row of plan.lines.filter(x=>x.qty)){
            const copy={...row,lots:row.originalLots.map(a=>({...a}))};
            if(alignReceiptLots(copy,fresh.get(row.key))||JSON.stringify(copy.lots)!==JSON.stringify(row.originalLots))
                throw Error('Shipment status or receiving location changed. Review again.');
        }
        verifyReceipt();
        store.put({key:lock,value:p.token,ttl:300});
        store.remove({key});
        if(store.get({key:lock})!==p.token)throw Error('Another receipt request is in progress.');
        log.audit({title:'IBS receive confirmed',details:{id,actor,lines:plan.lines.map(l=>[l.key,l.qty])}});
        const reference=r.save();
        log.audit({title:'IBS receive submitted',details:{id,actor,reference}});
        let receipts=[];
        try{
            const after=receiptNumbers(id);
            receipts=Object.keys(after).filter(k=>!before[k]).map(k=>after[k]);
        }catch(e){log.error({title:'IBS receipt lookup',details:e});}
        return {reference,receipts};
    }

    function saveDetails(payload, actorId) {
        const shipmentId = validId(payload.shipmentId);
        if (!Array.isArray(payload.lines) || (!payload.lines.length && !HEADER_EDITS.some(config => payload[config.key] !== undefined))) throw Error('No changes to submit.');
        const shipment = record.load({type: 'inboundshipment', id: shipmentId, isDynamic: false});
        let transitChanged = false;
        const headerChanges = [];
        if (HEADER_EDITS.some(config => payload[config.key] !== undefined)) {
            const searchId = runtime.getCurrentScript().getParameter({name:PARAM});
            if (!searchId) throw Error('Set the deployment parameter ' + PARAM + '.');
            const scope = search.load({id:searchId});
            scope.filters = scope.filters.concat(search.createFilter({name:'internalid',operator:search.Operator.ANYOF,values:shipmentId}));
            if (!scope.run().getRange({start:0,end:1}).length) throw Error('This shipment is no longer included in the configured search.');
            HEADER_EDITS.forEach(config => {
                if (payload[config.key] === undefined) return;
                const desired = text(payload[config.key]);
                const ids = config.options ? ['', ...config.options.map(option => option.id)] : config.ids;
                if (!config.date && (ids ? !ids.includes(desired) : desired.length > config.maxLength)) throw Error('Invalid ' + config.label + '.');
                const stored = shipment.getValue({fieldId:config.field});
                const current = config.date ? isoDate(stored) : text(stored);
                if (current !== desired) {
                    if (current !== text(payload[config.original])) throw Error(config.label + ' changed in NetSuite. Refresh the page before submitting.');
                    const value = config.date ? (desired ? parseDate(desired, config.label + ' date') : null) : desired;
                    shipment.setValue({fieldId:config.field,value});
                    headerChanges.push(config.field);

                }
            });
        }
        const changed = new Set();
        const seen = new Set();
        for (const change of payload.lines) {
            if (runtime.getCurrentScript().getRemainingUsage() < 180) throw Error('Too many edited lines in one submission. Submit fewer lines at a time. No changes were saved for this shipment.');
            const lineId = validId(change.lineId);
            const itemId = validId(change.itemId);
            const inventoryId = text(change.inventoryId);
            const poId = validId(change.poId);
            const index = findLine(shipment, lineId, inventoryId, poId);
            if (seen.has(index)) throw Error('The same IBS line was edited through multiple search rows. Submit changes from one row for that IBS line.');
            seen.add(index);
            if (change.labelInstructions !== undefined) {
                itemScope(shipmentId, itemId, poId, lineId);
                if (typeof change.labelInstructions !== 'string' || change.labelInstructions.length > ITEM_MEMO_MAX_LENGTH) {
                    throw Error('Enter Label Instructions of up to ' + ITEM_MEMO_MAX_LENGTH + ' characters.');
                }
                const current = text(shipment.getSublistValue({sublistId:'items',fieldId:LABEL_INSTRUCTIONS_FIELD,line:index}));
                if (change.labelInstructions !== current) {
                    if (current !== text(change.labelInstructionsOriginal)) throw Error('Label Instructions changed in NetSuite. Refresh before submitting.');
                    shipment.setSublistValue({sublistId:'items',fieldId:LABEL_INSTRUCTIONS_FIELD,line:index,value:change.labelInstructions});
                    changed.add(index);
                }
            }
            if (change.itemMemo !== undefined) {
                itemScope(shipmentId, itemId, poId, lineId);
                if (typeof change.itemMemo !== 'string' || change.itemMemo.length > ITEM_MEMO_MAX_LENGTH) {
                    throw Error('Enter an Item Memo of up to ' + ITEM_MEMO_MAX_LENGTH + ' characters.');
                }
                const current = text(shipment.getSublistValue({sublistId:'items',fieldId:ITEM_MEMO_FIELD,line:index}));
                if (current !== change.itemMemo) {
                    if (current !== text(change.itemMemoOriginal)) throw Error('Item Memo changed in NetSuite. Refresh before submitting.');
                    shipment.setSublistValue({sublistId:'items',fieldId:ITEM_MEMO_FIELD,line:index,value:change.itemMemo});
                    changed.add(index);
                }
            }
            if (change.openIssue !== undefined) {
                itemScope(shipmentId, itemId, poId, lineId);
                const desired = text(change.openIssue);
                if (!['','1','2','3','4'].includes(desired)) throw Error('Invalid Open Issue.');
                const current = text(shipment.getSublistValue({sublistId:'items',fieldId:'custrecord_mi_open_issue',line:index}));
                if (current !== desired) {
                    if (current !== text(change.openIssueOriginal)) throw Error('Open Issue changed in NetSuite. Refresh the page before submitting.');
                    shipment.setSublistValue({sublistId:'items',fieldId:'custrecord_mi_open_issue',line:index,value:desired});
                    changed.add(index);
                }
            }
            if (change.qcStatus !== undefined) {
                itemScope(shipmentId, itemId, poId, lineId);
                const desired = text(change.qcStatus);
                if (desired && !DROPDOWN_OPTIONS.qcStatus.some(option => option.id === desired)) throw Error('Invalid QC Status.');
                const current = text(shipment.getSublistValue({sublistId:'items',fieldId:QC_FIELD,line:index}));
                if (current !== desired) {
                    if (current !== text(change.qcOriginal)) throw Error('QC Status changed in NetSuite. Refresh the page before submitting.');
                    shipment.setSublistValue({sublistId:'items',fieldId:QC_FIELD,line:index,value:desired});
                    changed.add(index);
                    log.debug({title:'IBS QC Status changed',details:{shipmentId,itemId,lineId,previous:current,status:desired}});
                }
            }
            let savedState;
            const currentState = () => savedState || (savedState = currentSearchState(shipmentId, poId, itemId, inventoryId, lineId));
            const restoreMissing = (rows, detail) => {
                if (inventoryId && detail.rules.statuses && Array.isArray(rows) && rows.some(r => !r.status)) {
                    reuseSavedStatuses(rows, currentState().inventory.rows);
                }
            };
            if (change.locationId !== undefined) {
                itemScope(shipmentId, itemId, poId, lineId);
                const desiredLocation = text(validId(change.locationId));
                const currentLocation = text(shipment.getSublistValue({sublistId:'items',fieldId:'receivinglocation',line:index}));
                if (currentLocation !== desiredLocation) {
                    if (currentLocation !== text(change.locationOriginal)) throw Error('Receiving Location changed in NetSuite. Refresh before submitting.');
                    const availableLocation = search.create({type:'location',filters:[['internalid','anyof',desiredLocation],'AND',['isinactive','is','F']],columns:['internalid']}).run().getRange({start:0,end:1});
                    if (!availableLocation.length) throw Error('Select an active receiving location.');
                    const detail = getDetail({shipmentId,lineId,itemId,inventoryId,poId}, shipment);
                    const rowsToValidate = change.rows !== undefined ? change.rows : detail.inventory.rows;
                    detail.bins = detail.rules.bins ? options('bin', [['location','anyof',desiredLocation],'AND',['inactive','is','F']], 'binnumber') : [];
                    restoreMissing(rowsToValidate, detail);
                    validateRows(rowsToValidate, detail);
                    shipment.setSublistValue({sublistId:'items',fieldId:'receivinglocation',line:index,value:Number(desiredLocation)});
                    changed.add(index);
                }
            }
            if (change.rows === undefined) continue;
            const detail = getDetail({shipmentId, lineId, itemId, inventoryId, poId}, shipment);
            if (snapshot(currentState()) !== change.snapshot) {
                throw Error('Shipment quantities or inventory details changed for ' + detail.item + '. Refresh the page before submitting.');
            }
            restoreMissing(change.rows, detail);
            const total = validateRows(change.rows, detail);
            changed.add(index);
            try {
                writeAssignments(shipment, index, change.rows, detail);
            } catch (error) {
                log.error({title:'IBS assignment update failed',details:{shipmentId,poId,itemId,lineId,line:index,before:detail.inventory.rows.length,after:change.rows.length,error:error.message}});
                throw error;
            }
            log.debug({title: 'IBS line validated', details: {shipmentId, lineId, before:detail.inventory.rows.length, rows: change.rows.length, total, maximum: detail.max}});
        }
        if (!changed.size && !headerChanges.length) return {id:shipmentId,lines:0};
        // Read the record after applying draft dates. Never accept a status supplied by the browser.
        const stages = ['oceanDate','portDate','terminalDate','yardDate'];
        const stage = stages.reduce((last, key, i) => {
            const fieldId = SHIPMENT_FIELDS.find(f => f.key === key).field;
            return shipment.getValue({fieldId}) ? String(i + 1) : last;
        }, '');
        if (stage && stage !== text(shipment.getValue({fieldId:TRANSIT_FIELD}))) {
            shipment.setValue({fieldId:TRANSIT_FIELD,value:stage});
            transitChanged = true;
            headerChanges.push(TRANSIT_FIELD);
        }
        const id = shipment.save({enableSourcing: true, ignoreMandatoryFields: false});
        if(payload.lines.some(line=>line.rows && !line.rows.length)){
            const reload=record.load({type:'inboundshipment',id,isDynamic:false});
            for(const line of payload.lines.filter(l=>l.rows && !l.rows.length)){
                if(readAssignments(reload,findLine(reload,line.lineId)).rows.length) throw Error('NetSuite retained the last inventory assignment. Refresh to review the saved shipment.');
            }
        }
        log.audit({title: 'IBS line changes saved', details: {shipmentId: id, lines: Array.from(changed), transitChanged, headerChanges, userId: actorId}});
        return {id, lines: changed.size, transitChanged, headerChanges};
    }

    function buildPage(endpoint) {
        return '<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>' + TITLE + '</title><style>' + styles() + '</style></head><body>' +
            '<main><header><div><h1>' + TITLE + '</h1><p>Review shipments and validate inventory details</p></div><div><button id="refresh">Refresh</button> <button id="submit" class="primary" disabled>Submit</button></div></header>' +
            '<section class="metrics"><div><b id="shipCount">0</b>Shipments</div><div><b id="lineCount">0</b>Item Lines</div><div><b id="editCount">0</b>Pending Changes</div></section>' +
            '<form id="filters">' + [['ibs','Shipment Number'],['container','Container Number'],['seal','Seal Number'],['eta','ETA Week Number'],['vessel','Vessel']].map(([name,label]) =>
                '<div class="filter-field"><label for="filter-' + name + '">' + label + '</label><input id="filter-' + name + '" name="' + name + '" autocomplete="off" role="combobox" aria-expanded="false" aria-controls="choices-' + name + '" placeholder="Type to search"><div id="choices-' + name + '" class="filter-choices" hidden></div></div>').join('') +
                '<div class="filter-field"><label for="filter-transit">Transit Status</label><select id="filter-transit"><option value="">All</option><option value="1">Ocean</option><option value="2">Port</option><option value="3">Terminal</option><option value="4">Yard</option></select></div>' +
                '<div class="filter-field"><label for="filter-shipment-status">INBSHIP Status</label><select id="filter-shipment-status"><option value="">All</option>' +
                SHIPMENT_STATUSES.filter(status => !status.allOnly).map(status => '<option value="' + status.id + '"' + (status.id === 'inTransit' ? ' selected' : '') + '>' + status.name + '</option>').join('') +
                '</select></div><button type="button" id="clear">Clear</button></form>' +
            '<section class="shipment-tools"><details><summary>Columns</summary><div id="shipment-columns"></div></details>' +
            '<button id="highlight-selected" disabled>Toggle red highlight</button><button id="export-selected" disabled>Export for 18 Wheels (CSV)</button>' +
            '<button id="print-selected" disabled>Print container receipts</button></section>' +
            '<section id="print-receipts" aria-label="Container receipts"></section><div id="message" role="status"></div><div class="table-wrap"><table id="shipments"></table></div><footer>Open + to view item lines. Click Inventory Detail to view or edit assignments.</footer></main>' +
            '<div id="modal" class="modal" role="dialog" aria-modal="true" aria-label="Inventory Detail" hidden><div class="dialog"><div class="dialog-head"><strong>Inventory Detail</strong><button id="close">×</button></div><div id="detailBody" class="dialog-body"></div><div class="dialog-actions"><button id="cancel">Cancel</button><button id="ok" class="primary">OK</button></div></div></div>' +
            '<div id="imageModal" class="modal" role="dialog" aria-modal="true" aria-label="Image preview" hidden><div class="image-dialog"><button id="closeImage">Close</button><img id="largeImage" alt="Full size image"></div></div>' +
            '<script>(' + client.toString() + ')(' + JSON.stringify(endpoint).replace(/</g, '\\u003c') + ',' + JSON.stringify(SHIPMENT_STATUSES.map(status => status.id)) + ',' + JSON.stringify(DROPDOWN_OPTIONS) + ',' + ITEM_MEMO_MAX_LENGTH + ',' + JSON.stringify(SHIPMENT_FIELDS) + ');</script></body></html>';
    }

    function styles() {
        return `.mi-uploaded{display:flex;gap:4px;max-width:150px;overflow-x:auto;scrollbar-width:thin;margin:3px auto;min-width:1px;min-height:1px}.mi-uploaded:empty{margin:0}.mi-uploaded button{display:block;flex:0 0 46px;width:46px;height:46px;padding:0;overflow:hidden;border:1px solid #ccd8e6;border-radius:6px;background:#f5f8fc;cursor:zoom-in}.mi-uploaded button img{width:100%;height:100%;object-fit:contain;pointer-events:none}.mi-photo-cell .photo-controls{margin:4px auto 0}.mi-photo-cell .photo-controls button:has(.mi-photo-count){display:flex;gap:4px;padding:0 6px;width:auto;color:#164c87}.mi-photo-count{font:600 12px Arial;pointer-events:none}#cameraDialog{width:min(540px,88vw);max-height:85vh;overflow:auto;padding:18px;color:#142d48}#cameraDialog video[hidden],#cameraDialog button[hidden]{display:none!important}#cameraDialog video{max-height:32vh!important;width:100%}.pic-head,.pic-tools{display:flex;align-items:center;gap:10px;margin:10px 0}.pic-head{justify-content:space-between;font-size:16px}.pic-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(126px,1fr));gap:10px;max-height:40vh;overflow:auto}.pic-grid>div{background:#f2f6fb;padding:7px;border-radius:8px}.pic-grid img{width:100%;height:108px;object-fit:contain;cursor:zoom-in;display:block}.pic-grid>div:has(.zoom){grid-column:1/-1}.pic-grid img.zoom{height:auto;cursor:zoom-out}.pic-grid button{font-size:11px;padding:3px;margin-left:6px}.pic-grid span{color:#295977;font-size:12px}#attachPhotos{background:#185fba;color:white}#shipments>tbody>tr.milestone-late>td{background:#ffd7d7!important}#shipments>tbody>tr.milestone-late>td:first-child{box-shadow:inset 4px 0 #b42318}.line-tools,.photo-controls{display:flex;align-items:center;gap:7px;width:max-content}.line-tools .shipment-select{margin:0;width:14px;height:14px}.photo-controls{margin-top:3px;min-width:45px;justify-content:center}.photo-controls button{width:24px;height:24px;display:grid;place-items:center;padding:0;font-size:16px;line-height:1}.photo-controls svg{width:14px;height:14px;pointer-events:none}.photo-controls img{cursor:pointer}#cameraDialog{border:0;border-radius:10px;max-width:90vw}#cameraDialog::backdrop{background:#10203888}#cameraDialog video{display:block;max-width:80vw;max-height:60vh}.filter-field{position:relative}.filter-choices{position:absolute;top:100%;left:0;right:0;max-height:250px;overflow:auto;background:white;border:1px solid #bdc7d8;border-radius:5px;box-shadow:0 8px 20px #122d4a22;z-index:5}.filter-choices button{display:block;width:100%;text-align:left;border:0;border-radius:0;font-weight:normal}.filter-choices button:hover{background:#e8eef7}.inv-entry{display:flex;gap:8px;flex-wrap:wrap;align-items:end;margin-bottom:16px}.inv-entry label{flex:1;min-width:120px}.inventory-icon{width:20px;height:20px;object-fit:contain}.detail-button{border:0!important;background:transparent!important;padding:3px!important}*{box-sizing:border-box}body{margin:0;background:#f3f6fa;color:#24364b;font:13px Arial,sans-serif}main{margin:20px;border:1px solid #d7dde7;border-radius:8px;overflow:hidden;background:white}header{background:#122d4a;color:white;padding:22px;display:flex;justify-content:space-between;align-items:center;gap:20px}h1{font-size:22px;margin:0}header p{margin:7px 0 0;color:#c4d2e1}button{cursor:pointer;background:white;color:#24364b;border:1px solid #bdc7d8;border-radius:5px;padding:8px 13px;font-weight:bold}button.primary{background:#1664c0;border-color:#1664c0;color:white}button:disabled{opacity:.5;cursor:default}.metrics{display:flex;gap:14px;background:#f8fafc;padding:18px}.metrics>div{background:white;border:1px solid #dce3ed;border-radius:7px;padding:14px 22px;min-width:160px;color:#64748b}.metrics b{display:block;font-size:25px;color:#163b63;margin-bottom:5px}form{display:flex;gap:12px;padding:16px;align-items:end;border-bottom:1px solid #d7dde7;flex-wrap:wrap}label{display:block;font-size:11px;font-weight:bold}input,select{display:block;margin-top:5px;width:100%;border:1px solid #bdc7d8;border-radius:5px;padding:7px;background:white;color:#24364b}form input{width:230px}#message{padding:12px 16px;white-space:pre-wrap}#message:empty{display:none}.error{color:#a52727;background:#fff0ef}.success{color:#17603c;background:#edf9f2}.table-wrap{overflow:auto;max-height:65vh}table{border-collapse:separate;border-spacing:0;width:100%;font-size:12px}th{background:#e8eef7;color:#24364b;border-bottom:1px solid #cad4e3;border-right:1px solid #d8e0ea;padding:10px;text-align:left;white-space:nowrap}#shipments>thead th{position:sticky;top:0;z-index:1}td{border-bottom:1px solid #e6ebf2;border-right:1px solid #edf1f6;padding:9px;vertical-align:middle;min-width:90px}tr:hover>td{background:#f8fbff}#shipments>tbody>tr.eta-overdue>td{background:#fff0ef}#shipments>tbody>tr.eta-overdue>td:first-child{box-shadow:inset 3px 0 #b42318}.eta-overdue-label{display:block;color:#a52727;font-weight:bold}td:first-child{min-width:40px}a{color:#165ba7;text-decoration:none;font-weight:bold}a:hover{text-decoration:underline}.expanded>td{padding:14px;background:#f9fbfd}.item-scroll{overflow:auto;max-width:calc(100vw - 100px)}.item-scroll table{min-width:1120px}.expander{padding:2px;width:24px;height:24px}.thumb{width:45px;height:45px;object-fit:contain;cursor:zoom-in}.detail-button{color:#1664c0;font-size:19px;padding:3px 8px}.filled{color:#168052}.dirty{background:#fff4d5!important} .shipment-tools{display:flex;align-items:flex-start;gap:10px;flex-wrap:wrap;padding:10px 16px}.shipment-tools summary{cursor:pointer;padding:8px}.shipment-tools label{display:flex;gap:6px;align-items:center;padding:3px 8px}.shipment-tools input,.shipment-select{width:auto;margin:0}tfoot td{font-weight:bold;background:#e8eef7}#shipments>tbody>tr.manual-highlight>td{background:#fde2df}#print-receipts{display:none}@media print{
@page{size:letter portrait;margin:12mm 11mm}
body:has(#print-receipts:not(:empty)){background:white;print-color-adjust:exact;-webkit-print-color-adjust:exact}
main:has(#print-receipts:not(:empty))>:not(#print-receipts),body>div{display:none!important}
main:has(#print-receipts:not(:empty)){border:0;margin:0;overflow:visible;border-radius:0}
#print-receipts:not(:empty){display:block;color:#19334b;font:9pt/1.28 Arial,sans-serif;overflow-wrap:anywhere}
#print-receipts article+article{break-before:page}
#print-receipts .rc-head{display:flex;align-items:center;justify-content:space-between;border-top:4pt solid #113756;border-bottom:1pt solid #113756;padding:9pt 0;gap:12pt}
#print-receipts h2{font-size:19pt;letter-spacing:-.45pt;margin:2pt 0 0}
#print-receipts .rc-brand{font-size:8pt;font-weight:bold;letter-spacing:1.5pt;color:#126a68}
#print-receipts .rc-id{text-align:right;font-size:13pt;font-weight:bold}
#print-receipts .rc-id div{font-size:10pt;color:#126a68;margin-top:2pt}
#print-receipts .rc-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:6pt 10pt;padding:7pt 0;border-bottom:.65pt solid #c1cfd9;break-inside:avoid}
#print-receipts .rc-grid>div{min-width:0}
#print-receipts .rc-key{display:block;text-transform:uppercase;color:#496277;letter-spacing:.35pt;font:bold 7pt Arial;margin-bottom:2pt}
#print-receipts .rc-band{background:#edf5f7;padding:7pt 6pt;font-weight:bold;font-size:10pt}
#print-receipts .rc-dates{grid-template-columns:repeat(5,1fr);border-left:2pt solid #13837e;padding-left:6pt}
#print-receipts .rc-note{margin:6pt 0;white-space:pre-line;break-inside:avoid}
#print-receipts table{border-collapse:collapse;table-layout:fixed;width:100%;font:8.5pt/1.25 Arial;color:#162f44;margin-top:8pt}
#print-receipts thead{display:table-header-group}
#print-receipts tr{break-inside:avoid}
#print-receipts th,#print-receipts td{min-width:0;padding:5pt 3pt;vertical-align:top;white-space:normal;border:0;border-bottom:.6pt solid #bcccd6;text-align:right;font-variant-numeric:tabular-nums}
#print-receipts th{font-size:7.5pt;color:#113756;background:#dce8ef;border-top:1.2pt solid #113756;border-bottom:.8pt solid #688397}
#print-receipts th:nth-child(-n+2),#print-receipts td:nth-child(-n+2){text-align:left}
#print-receipts .rc-context th{background:white;color:#126a68;font-size:9pt;letter-spacing:.2pt;border:0;padding:3pt 0 5pt}
#print-receipts .rc-context span{float:right;color:#39546a}
#print-receipts .rc-sub{font-size:8pt;margin-top:2pt;white-space:pre-line;color:#344e63}
#print-receipts .rc-sub b{color:#126a68}
#print-receipts .rc-sign{margin-top:26pt;display:grid;grid-template-columns:2fr 1fr 2fr;gap:18pt;break-inside:avoid}
#print-receipts .rc-sign span{border-top:.75pt solid #617b8b;padding-top:4pt}
}
#shipments>tbody>tr>td.required-blank{background:#fff2cc}footer{padding:13px 16px;color:#667085}.modal{position:fixed;inset:0;z-index:10;display:flex;align-items:center;justify-content:center;background:rgba(15,23,42,.38)}[hidden]{display:none!important}.dialog{width:min(1100px,calc(100vw - 32px));max-height:calc(100vh - 44px);overflow:auto;background:white;border:1px solid #c9d4e4;border-radius:8px;box-shadow:0 24px 70px rgba(15,23,42,.24)}.dialog-head{display:flex;justify-content:space-between;align-items:center;padding:12px 14px;background:#e8eef7;border-bottom:1px solid #cad4e3}.dialog-head strong{font-size:15px}.dialog-body{padding:16px}.dialog-actions{display:flex;justify-content:flex-end;gap:8px;padding:12px 14px;border-top:1px solid #d7dde7}.detail-summary{display:flex;gap:25px;flex-wrap:wrap;margin-bottom:15px}.detail-summary b{display:block;margin-top:4px}#shipments .receive-open,.receive-dialog .receive-post{background:#1764bb;color:white;border:1px solid #155ba8}
#shipments .receive-open{display:block;font-size:11px;line-height:16px;padding:3px 7px;margin:5px auto 0}
#shipments .line-tools{margin:auto}
.receive-dialog{width:min(900px,92vw);max-height:88vh;border:0;border-radius:10px;padding:22px;color:#15304c;box-shadow:0 12px 44px #102a4630}
.receive-dialog::backdrop{background:#102a4666}
.receive-dialog h2{font-size:19px;margin:0 0 10px}
.receive-table{overflow:auto;max-height:49vh}
.receive-table table{width:100%}
.receive-table td,.receive-table th{white-space:normal;padding:10px;text-align:left;min-width:90px}
.receive-dialog .receive-alert{color:#981f17;background:#fff1ef;font-weight:600;padding:10px}
.receive-actions{display:flex;justify-content:flex-end;gap:10px}
.receive-dialog .receive-post:disabled{background:#ebeff5;color:#677689;border-color:#dae1eb}
.inventory-wrap{overflow:auto}#detailBody .inventory-wrap tr.controlled-row>td{background:var(--assignment-color)!important;color:#142d48}#detailBody .inventory-wrap tr.controlled-row>td:last-child{white-space:nowrap}.inventory-wrap input,.inventory-wrap select{min-width:110px}.inventory-wrap input[type=number]{width:95px;min-width:95px}.image-dialog{background:white;padding:15px;border-radius:8px;max-width:94vw}.image-dialog img{display:block;max-width:90vw;max-height:80vh;margin-top:10px}.hint{color:#667085;padding:10px 0}.empty{text-align:center;padding:40px;color:#64748b}@media(max-width:700px){main{margin:8px}header{align-items:flex-start;flex-direction:column}.metrics{gap:6px}.metrics>div{min-width:0;padding:12px;flex:1}h1{font-size:19px}}`;
    }

    function client(endpoint, shipmentStatuses, dropdownOptions, itemMemoMaxLength, shipmentFields) {
        const $ = id => document.getElementById(id);
        const escape = value => String(value == null ? '' : value).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
        const transitOptions = [{id:'1',name:'Ocean'},{id:'2',name:'Port'},{id:'3',name:'Terminal'},{id:'4',name:'Yard'}];
        const headerEdits = [
            ...shipmentFields,
            {field:'custrecord_mi_container_type',key:'containerType',original:'containerTypeOriginal',label:'Container Type',options:dropdownOptions.containerType},
            {field:'custrecord_voyage_reference',key:'voyage',original:'voyageOriginal',label:'Voyage Reference',text:true,maxLength:300,highlightBlank:true},
            {field:'memo',key:'memo',original:'memoOriginal',label:'Memo',text:true,maxLength:4000},
            {field:'custrecord_mi_assigned_lumper',key:'lumper',original:'lumperOriginal',label:'Assigned Lumper',options:[{id:'1',name:'Cole'},{id:'2',name:'Midas'}]},
            {field:'custrecord_mi_drayage',key:'drayage',original:'drayageOriginal',label:'Assigned Drayage',options:[{id:'1',name:'Carmel'},{id:'2',name:'18 Wheels'}]}
        ];
        // Calendar weeks start Monday. UTC day arithmetic avoids daylight-saving offsets.
        function etaWeekLabel(iso, now = new Date()) {
            if (!iso) return '';
            const parts = iso.split('-').map(Number);
            const eta = Date.UTC(parts[0], parts[1] - 1, parts[2]);
            const today = Date.UTC(now.getFullYear(), now.getMonth(), now.getDate());
            const weekStart = today - ((now.getDay() + 6) % 7) * 86400000;
            const weeks = Math.floor((eta - weekStart) / (7 * 86400000));
            if (!Number.isFinite(weeks) || weeks < 0) return '';
            return weeks === 0 ? '(This week)' : '(' + weeks + (weeks === 1 ? ' week)' : ' weeks)');
        }
        function qcChoices(value) {
            const retired = {'1':'Release','3':'Pending QC Release'}[value];
            return options(dropdownOptions.qcStatus, retired ? '' : value) +
                (retired ? '<option selected disabled hidden value="' + escape(value) + '">' + escape(retired) + ' (inactive)</option>' : '');
        }
        const openIssueOptions = [{id:'1',name:'Pricing'},{id:'2',name:'Quantity'},{id:'3',name:'Freight'},{id:'4',name:'New Item'}];
        const selected = {ibs:'',container:'',seal:'',eta:'',vessel:''};
        const filterFields = {ibs:'shipmentnumber',container:'custrecord157',seal:'custrecord158',eta:'expectedshippingdate',vessel:'vesselnumber'};
        let data = {columns: [], shipments: []}, expanded = new Set(), edits = {}, active = null, busy = false;
        const key = (shipmentId, lineId) => shipmentId + ':' + lineId;
        const message = (value, error) => { $('message').textContent = value; $('message').className = error ? 'error' : 'success'; };
        async function request(action, params, payload) {
            const address = new URL(endpoint, location.origin);
            address.searchParams.set('action', action);
            Object.entries(params || {}).forEach(([k,v]) => address.searchParams.set(k, v));
            const response = await fetch(address, payload ? {method:'POST', credentials:'same-origin', headers:{'Content-Type':'application/json'}, body:JSON.stringify(payload)} : {credentials:'same-origin', cache:'no-store'});
            const result = await response.json();
            if (result.code === 'LOGIN_REQUIRED') {
                window.onbeforeunload = null;
                window.location.replace(result.loginUrl);
                throw Error(result.error);
            }
            if (!result.ok) throw Error(result.error || 'Request failed.');
            return result.data;
        }
        function setBusy(value) {
            busy = value;
            $('submit').disabled = value || !Object.keys(edits).length;
            $('refresh').disabled = value;
            $('filters').querySelectorAll('button,input,select').forEach(e => e.disabled = value);
            updateShipmentActions();
            $('shipments').querySelectorAll('select,button,input,textarea').forEach(e => e.disabled = value || e.dataset.readonly === 'true');
        }
        function cell(values) {
            return (values || []).map(c => {
                if (c.isImage && !c.image) return '<span class="hint">Image unavailable</span>';
                if (c.image) return '<img class="thumb" src="' + escape(c.image) + '" data-image="' + escape(c.image) + '" alt="' + escape(c.text) + '">';
                return c.url ? '<a target="_blank" rel="noopener" href="' + escape(c.url) + '">' + escape(c.text) + '</a>' : escape(c.text);
            }).join('<br>');
        }
        function filterValues(shipment, name) {
            const column = data.columns.find(c => !c.join && c.name === filterFields[name]);
            const cells = column ? shipment.cells[column.key] || [] : [];
            if (name !== 'eta') return cells.map(c => c.text);
            return expectedEtaWeeks(cells).map(eta => String(eta.week));
        }

        function expectedEtaWeeks(cells) {
            return cells.flatMap(cell => {
                if (!cell.isoDate) return [];
                const date = new Date(cell.isoDate + 'T00:00:00Z');
                if (!Number.isFinite(date.getTime())) return [];
                date.setUTCDate(date.getUTCDate() + 35);
                const daysSinceMonday = (date.getUTCDay() + 6) % 7;
                const nextMonday = date.getTime() + (7 - daysSinceMonday) * 86400000;
                // The ISO week belongs to the year of its Thursday.
                date.setUTCDate(date.getUTCDate() + 3 - daysSinceMonday);
                const year = date.getUTCFullYear();
                const week = Math.floor((date.getTime() - Date.UTC(year, 0, 1)) / 604800000) + 1;
                return [{week, nextMonday}];
            });
        }
        function filteredShipments() {
            const transit = $('filter-transit').value;
            return data.shipments.filter(s =>
                Object.keys(selected).every(name => !selected[name] || filterValues(s,name).includes(selected[name])) &&
                (!transit || milestone(s).id === transit));
        }
        function milestone(s, today, savedOnly = false) {
            const draft = savedOnly ? {} : edits[key(s.id,'header')] || {};
            const stored = name => {
                const col = data.columns.find(c => !c.join && c.name === name);
                return (col && s.cells[col.key] || [])[0] || {};
            };
            const old = stored('custrecord_transit_status');
            let id = old.value || '';
            const dates = ['ocean','port','terminal','yard'].map((name,i) => {
                const date = draft[name+'Date'] ?? stored('custrecord_mi_ibs_'+name+'_date').isoDate;
                if (date) id = String(i+1);
                return date;
            });
            const late = [];
            [21,3,7].forEach((days,i) => {
                if (dates[i] && !dates[i+1] && today >= Date.parse(dates[i]+'T00:00:00Z') + days*86400000)
                    late.push(transitOptions[i+1].name + ' overdue');
            });
            const option = transitOptions.find(o => o.id === id);
            return {id, label:option ? option.name : old.text || '', late:late.join(', ')};
        }
        function headerText(shipment,column) {
            return column.name === 'custrecord_transit_status' ? milestone(shipment).label : plainCell(shipment.cells[column.key]);
        }
        function hideChoices() {
            Object.keys(selected).forEach(name => { $('choices-'+name).hidden = true; $('filter-'+name).setAttribute('aria-expanded','false'); });
        }
        function showChoices(name, query) {
            hideChoices();
            const list = $('choices-'+name);
            const values = Array.from(new Set(data.shipments.reduce((all,s) => all.concat(filterValues(s,name)),[]).filter(Boolean)))
                .filter(value => value.toLowerCase().includes(query.toLowerCase())).sort((a,b) => a.localeCompare(b,undefined,{numeric:true}));
            list.innerHTML = '';
            [''].concat(values).forEach(value => {
                const button = document.createElement('button'); button.type = 'button'; button.textContent = value || 'All';
                button.onmousedown = event => event.preventDefault();
                button.onclick = () => { selected[name] = value; $('filter-'+name).value = value; hideChoices(); render(); };
                list.appendChild(button);
            });
            list.hidden = false; $('filter-'+name).setAttribute('aria-expanded','true');
        }
        function qcInventory(qc) {
            return ({'6':'5','7':'5','2':'3','4':'1','5':'6'})[qc] || '';
        }
        function applyQc(l,draft,value) {
            l.qcInitial=value;
            if(value===l.qcOriginal){delete draft.qcStatus; delete draft.qcOriginal;}
            else {draft.qcStatus=value; draft.qcOriginal=l.qcOriginal;}
            const status=qcInventory(value);
            if(!status || !l.detail.rules.statuses)return;
            const original=l.detail.inventory.rows;
            const rows=(draft.rows || original).map(r=>['4','8'].includes(String(r.status))?r:{...r,status});
            if(JSON.stringify(rows)===JSON.stringify(original)){delete draft.rows;delete draft.snapshot;}
            else {draft.rows=rows;draft.snapshot=l.detail.snapshot;}
        }
        function defaultQcDrafts() {
            data.shipments.forEach(s => s.lines.forEach(l => {
                if (s.editable && l.qcEnabled && l.qcInitial !== l.qcOriginal && l.qcFromIssue) {
                    const k = key(s.id,l.id);
                    if (!edits[k]) {
                        edits[k]={shipmentId:s.id,lineId:l.id,itemId:l.itemId,poId:l.poId,inventoryId:l.detail.inventory.id};
                        applyQc(l,edits[k],l.qcInitial);
                    }
                }
            }));
        }
        function mergeChanges(lines) {
            const merged = {};
            lines.forEach(line => {
                const k = line.shipmentId + ':' + line.lineId;
                if (!merged[k]) { merged[k] = Object.assign({},line); return; }
                const target = merged[k];
                if (line.labelInstructions !== undefined) {
                    if (target.labelInstructions !== undefined && target.labelInstructions !== line.labelInstructions) throw Error('Conflicting Label Instructions on the same shipment line.');
                    target.labelInstructions = line.labelInstructions;
                    target.labelInstructionsOriginal = line.labelInstructionsOriginal;
                }
                if (line.itemMemo !== undefined) {
                    if (target.itemMemo !== undefined && target.itemMemo !== line.itemMemo) throw Error('Conflicting Item Memo values on the same shipment line.');
                    target.itemMemo = line.itemMemo;
                    target.itemMemoOriginal = line.itemMemoOriginal;
                }
                if (line.openIssue !== undefined) {
                    if (target.openIssue !== undefined && target.openIssue !== line.openIssue) throw Error('Conflicting Open Issue values on rows for the same IBS item line.');
                    target.openIssue = line.openIssue; target.openIssueOriginal = line.openIssueOriginal;
                }
                if (line.qcStatus !== undefined) {
                    if (target.qcStatus !== undefined && target.qcStatus !== line.qcStatus) throw Error('Conflicting QC Status values on rows for the same IBS item line.');
                    target.qcStatus = line.qcStatus; target.qcOriginal = line.qcOriginal;
                }
                if (line.locationId !== undefined) {
                    if (target.locationId !== undefined && target.locationId !== line.locationId) throw Error('Conflicting receiving locations on rows for the same IBS item line.');
                    target.locationId = line.locationId; target.locationOriginal = line.locationOriginal;
                }
                if (line.rows !== undefined) {
                    if (target.rows !== undefined && JSON.stringify(target.rows) !== JSON.stringify(line.rows)) throw Error('Conflicting inventory edits on rows for the same IBS item line.');
                    target.rows = line.rows; target.snapshot = line.snapshot;
                }
            });
            return Object.values(merged);
        }
        const selectedShipments = new Set();
        const markedShipments = new Set();
        const hiddenColumns = new Set(['cnContainer']);
        let shownShipments = [];
        let shipmentColumns = [];

        function plainCell(cells) {
            return (cells || []).map(cell => cell.text).filter(Boolean).join('; ');
        }

        function palletTotal(rows, getCells) {
            let total = 0;
            for (const row of rows) {
                const value = (getCells(row) || [])[0]?.value;
                if (value === '' || value == null) return 'Unavailable';
                const amount = Number(String(value).replace(/,/g, ''));
                if (!Number.isFinite(amount)) return 'Unavailable';
                total += amount;
            }
            return String(Number(total.toFixed(8)));
        }

        function selectedVisibleShipments() {
            return shownShipments.filter(shipment => selectedShipments.has(shipment.id));
        }

        function updateShipmentActions() {
            const disabled = busy || !selectedVisibleShipments().length;
            ['highlight-selected','export-selected','print-selected'].forEach(id => { $(id).disabled = disabled; });
        }

        function exportSelectedShipments() {
            const columns = shipmentColumns.filter(column => !hiddenColumns.has(column.key));
            const csvCell = value => {
                value = String(value);
                if (/^\s*[=+@-]/.test(value) || /^[\t\r\n]/.test(value)) value = "'" + value;
                return '"' + value.replace(/"/g, '""') + '"';
            };
            const lines = [columns.map(column => column.label)];
            selectedVisibleShipments().forEach(shipment => lines.push(columns.map(column =>
                column.key === 'expectedEtaWeek' ? shipmentEtaWeeks(shipment).map(eta => eta.week).join(', ') :
                    column.containerKey ? cnContainerValues(shipment, column).join('; ') : headerText(shipment,column))));
            const csv = lines.map(row => row.map(csvCell).join(',')).join('\r\n');
            const href = URL.createObjectURL(new Blob(['\uFEFF', csv], {type:'text/csv;charset=utf-8'}));
            const link = document.createElement('a');
            link.href = href;
            link.download = '18 Wheels - Inbound Shipments.csv';
            link.click();
            setTimeout(() => URL.revokeObjectURL(href), 1000);
        }

        async function printSelectedShipments() {
            const selected=selectedVisibleShipments();
            if(busy || !selected.length)return;
            const ids=selected.map(s=>String(s.id));
            if(Object.values(edits).some(e=>ids.includes(String(e.shipmentId))))return message('Submit pending changes for the selected shipments before printing.',true);
            setBusy(true);message('Preparing container receipts…');
            try {
                const {pdf}=await request('containerPacket',{}, {ids});
                const bytes=Uint8Array.from(atob(pdf),c=>c.charCodeAt(0));
                const href=URL.createObjectURL(new Blob([bytes],{type:'application/pdf'}));
                const link=document.createElement('a');
                link.href=href;link.download='Container-receipts-'+ids.length+'.pdf';
                document.body.appendChild(link);link.click();link.remove();
                setTimeout(()=>URL.revokeObjectURL(href),60000);
                message('Container receipt PDF ready for '+ids.length+' shipment(s).');
            } catch(e){message(e.message,true);} finally{setBusy(false);}
        }

        function cnContainerValues(shipment, column) {
            return (shipment.cells[column.containerKey] || []).map(container => container.text.trim().replace(/\d$/, ''));
        }

        function shipmentEtaWeeks(shipment) {
            const column = data.columns.find(c => !c.join && c.name === 'expectedshippingdate');
            return column ? expectedEtaWeeks(shipment.cells[column.key] || []) : [];
        }

        // Workbook order. Preserve any extra search columns after the listed fields.
        const mainOrder = [
            'shipmentnumber','custrecord157','cnContainer','custrecord158','expectedshippingdate',
            'custrecord_port_eta','expectedEtaWeek','vesselnumber','totalPallets','memo',
            'custrecord_mi_container_type','custrecord_conatiner_images','custrecord_voyage_reference',
            'custrecord_mi_ibs_shipper_name','custrecord_mi_ibs_port_dest','custrecord_mi_ibs_customs_cleared',
            'custrecord_mi_ibs_pickup_number','custrecord_mi_ibs_ocean_date','custrecord_mi_ibs_port_date',
            'custrecord_mi_ibs_terminal_date','custrecord_mi_drayage','custrecord_mi_ibs_yard_date',
            'custrecord_mi_assigned_lumper','custrecord_inbship_empty_at_terminal','custrecord_transit_status'
        ];
        const detailOrder = [
            'item','description','purchaseorder','vendor','quantityexpected','palletsExpected',
            'quantityreceived','quantityremaining','inventoryButton','custrecord_mi_ibs_item_memo',
            'receipt','custitem_atlas_item_image','custrecord_mi_open_issue','receivinglocation',
            'custrecord_mi_qc_status','custrecord_mi_label_instructions'
        ];
        function orderColumns(columns, order, pallet) {
            const rank = c => {
                const id = c === pallet ? 'palletsExpected' : c.join === 'itemreceipt' ? 'receipt' : c.name || c.key;
                const i = order.indexOf(id);
                return i < 0 ? order.length : i;
            };
            columns.sort((a,b) => rank(a) - rank(b));
        }
        function palletFooter(columns, pallet, total, controls) {
            if (!pallet) return '';
            const index = columns.indexOf(pallet) + (controls ? 1 : 0);
            const count = columns.length + (controls ? 1 : 0);
            const cells = Array.from({length:count}, (_,i) => {
                if (i === index) return '<td aria-label="Pallet total">' + escape(total) + '</td>';
                if (i === index - 1) return '<td style="text-align:right">Total</td>';
                return '<td></td>';
            });
            return '<tfoot><tr>' + cells.join('') + '</tr></tfoot>';
        }
        function render() {
            const shown = filteredShipments();
            shownShipments = shown;
            const allHeaders = data.columns.filter(c => c.section === 'header');
            const containerIndex = allHeaders.findIndex(c => !c.join && c.name === 'custrecord157');
            if (containerIndex >= 0) {
                allHeaders.splice(containerIndex + 1, 0, {key:'cnContainer',label:'CN Container #', containerKey:allHeaders[containerIndex].key});
            }
            const shippingDateColumn = allHeaders.find(c => !c.join && c.name === 'expectedshippingdate');
            if (shippingDateColumn) {
                const portEtaIndex = allHeaders.findIndex(c => !c.join && c.name === 'custrecord_port_eta');
                const etaIndex = portEtaIndex < 0 ? allHeaders.indexOf(shippingDateColumn) : portEtaIndex;
                allHeaders.splice(etaIndex + 1, 0, {key:'expectedEtaWeek',label:'ETA Week Number'});
            }
            orderColumns(allHeaders, mainOrder);
            shipmentColumns = allHeaders;
            const headers = allHeaders.filter(column => !hiddenColumns.has(column.key));
            $('shipment-columns').innerHTML = allHeaders.map(column =>
                '<label><input type="checkbox" data-column="' + escape(column.key) + '"' +
                (hiddenColumns.has(column.key) ? '' : ' checked') + '> ' + escape(column.label) + '</label>').join('');
            const now = new Date();
            const today = Date.UTC(now.getFullYear(), now.getMonth(), now.getDate());
            const items = data.columns.filter(c => c.section === 'item');
            const palletColumn = items.find(column => column.label.trim().replace(/\s+/g, ' ').toLowerCase() === 'qty pallets expected');
            items.push({key:'inventoryButton',label:'Inventory Detail'});
            orderColumns(items, detailOrder, palletColumn);
            let html = '<thead><tr><th></th>' + headers.map(c => '<th>' + escape(c.label) + '</th>').join('') + '</tr></thead><tbody>';
            shown.forEach(s => {
                const readOnly = s.editable ? '' : ' disabled data-readonly="true"';
                const etaWeeks = shipmentEtaWeeks(s);
                const overdue = etaWeeks.some(eta => today >= eta.nextMonday);
                const stage = milestone(s,today);
                const rowClasses = [stage.late ? 'milestone-late' : '', overdue ? 'eta-overdue' : '', markedShipments.has(s.id) ? 'manual-highlight' : ''].join(' ');
                html += '<tr class="' + rowClasses + '" title="' + escape(stage.late) + '"><td><div class="line-tools"><input class="shipment-select" type="checkbox" aria-label="Select shipment" data-select-shipment="' + escape(s.id) + '"' +
                    (selectedShipments.has(s.id) ? ' checked' : '') + '><button class="expander" aria-expanded="' + expanded.has(s.id) + '" data-expand="' + s.id + '">' + (expanded.has(s.id) ? '−' : '+') + '</button></div>' + (s.canReceive ? '<button type="button" class="receive-open" data-receive="'+escape(s.id)+'">Receive</button>' : '') + '</td>' + headers.map(c => {
                    if (c.key === 'expectedEtaWeek') {
                        const weeks = [...new Set(etaWeeks.map(eta => eta.week))].join('<br>');
                        return '<td>' + weeks + (overdue ? '<span class="eta-overdue-label">Overdue</span>' : '') + '</td>';
                    }
                    if (c.containerKey) {
                        return '<td>' + cnContainerValues(s, c).map(escape).join('<br>') + '</td>';
                    }
                    if (c.name === 'custrecord_transit_status') return '<td>' + escape(stage.label) +
                        (stage.late ? '<span class="eta-overdue-label">' + escape(stage.late) + '</span>' : '') + '</td>';
                    const config = !c.join && headerEdits.find(config => config.field === c.name);
                    if (config && config.date) {
                        const draft = edits[key(s.id,'header')];
                        const dirty = draft && draft[config.key] !== undefined;
                        const original = ((s.cells[c.key] || [])[0] || {}).isoDate || '';
                        return '<td class="' + (dirty ? 'dirty' : '') + '"><input type="date" aria-label="' + escape(config.label) +
                            '" data-header="' + config.key + '" data-shipment="' + escape(s.id) + '" value="' +
                            escape(dirty ? draft[config.key] : original) + '"' + (readOnly || (busy ? ' disabled' : '')) + '></td>';
                    }
                    if (config && config.text) {
                        const draft = edits[key(s.id,'header')];
                        const dirty = draft && draft[config.key] !== undefined;
                        const original = ((s.cells[c.key] || [])[0] || {}).value || '';
                        const value = escape(dirty ? draft[config.key] : original);
                        const attrs = ' aria-label="' + config.label + '" data-header="' + config.key +
                            '" data-shipment="' + escape(s.id) + '" maxlength="' + config.maxLength + '"' + (readOnly || (busy ? ' disabled' : ''));
                        const control = config.key === 'memo' ? '<textarea' + attrs + ' rows="2">' + value + '</textarea>' :
                            '<input' + attrs + ' type="text" value="' + value + '">';
                        const blankRequired = config.highlightBlank && !(dirty ? draft[config.key] : original).trim();
                        const cellClasses = [dirty ? 'dirty' : '', blankRequired ? 'required-blank' : ''].filter(Boolean).join(' ');
                        return '<td class="' + cellClasses + '">' + control + '</td>';
                    }
                    if (config) {
                        const draft = edits[key(s.id,'header')];
                        const original = ((s.cells[c.key] || [])[0] || {}).value || '';
                        const dirty = draft && draft[config.key] !== undefined;
                        const value = dirty ? draft[config.key] : original;
                        const classes = [dirty ? 'dirty' : '', config.highlightBlank && !value ? 'required-blank' : ''].filter(Boolean).join(' ');
                        return '<td class="' + classes + '"><select aria-label="' + escape(config.label) + '" data-header="' + config.key + '" data-shipment="' + escape(s.id) + '"' + (readOnly || (busy ? ' disabled' : '')) + '>' + options(config.options,value) + '</select></td>';
                    }
                    if (!c.join && c.name === 'custrecord_port_eta') {
                        return '<td>' + (s.cells[c.key] || []).map(value => {
                            const label = etaWeekLabel(value.isoDate);
                            return cell([value]) + (label ? '<br><span class="eta-weeks">' + escape(label) + '</span>' : '');
                        }).join('<br>') + '</td>';
                    }
                    if(c.name==='custrecord_conatiner_images')return photoCell(s.cells[c.key],key(s.id,'container'),s.editable);
                    return '<td>' + cell(s.cells[c.key]) + '</td>';
                }).join('') + '</tr>';
                if (expanded.has(s.id)) {
                    html += '<tr class="expanded"><td colspan="' + (headers.length + 1) + '"><div class="item-scroll"><table><thead><tr>' + items.map(c => '<th>' + escape(c.label) + '</th>').join('') + '</tr></thead><tbody>';
                    s.lines.forEach(l => {
                        const draft = edits[key(s.id,l.id)];
                        html += '<tr>' + items.map(c => {
                            if (c.key === 'inventoryButton') return '<td class="' + (draft ? 'dirty' : '') + '"><button class="detail-button ' + ((draft && draft.rows ? draft.rows.length : l.hasDetail) ? 'filled' : '') + '" title="View / Edit Inventory Detail" aria-label="View / Edit Inventory Detail" data-detail="' + s.id + ':' + l.id + '">' + '<img class="inventory-icon" alt="Inventory Detail" src="' + ((draft && draft.rows ? draft.rows.length : l.hasDetail) ? 'https://4975346.app.netsuite.com/core/media/media.nl?id=1590208&c=4975346&h=C0QEwtyJH1dHZQpRBa-s5Gkj_tIWUK06KzbGb5i1p9FSz5XH' :'https://4975346.app.netsuite.com/core/media/media.nl?id=1590209&c=4975346&h=SsYozvPlhRMh9HPIZd2PoVZQ777QN8JAT-ebSkdp7NZTcW7R' ) + '">' + '</button></td>';
                            if(c.name==='custitem_atlas_item_image')return photoCell(l.cells[c.key],key(s.id,l.id),s.editable);
                            if (c.name === 'custrecord_mi_label_instructions') {
                                const original = ((l.cells[c.key] || [])[0] || {}).value || '';
                                const dirty = draft && draft.labelInstructions !== undefined;
                                const value = (dirty ? draft.labelInstructions : original) || l.purchaseMemo;
                                return '<td class="' + (dirty ? 'dirty' : '') + '"><textarea aria-label="Label Instructions" data-label-instructions="' +
                                    escape(s.id + ':' + l.id) + '" maxlength="' + itemMemoMaxLength + '" rows="2"' +
                                    (readOnly || (busy ? ' disabled' : '')) + '>' + escape(value) + '</textarea></td>';
                            }
                            if (c.name === 'custrecord_mi_ibs_item_memo') {
                                const dirty = draft && draft.itemMemo !== undefined;
                                const original = ((l.cells[c.key] || [])[0] || {}).value || '';
                                return '<td class="' + (dirty ? 'dirty' : '') + '"><textarea aria-label="Item Memo" data-item-memo="' +
                                    escape(s.id + ':' + l.id) + '" maxlength="' + itemMemoMaxLength + '" rows="2"' +
                                    (readOnly || (busy ? ' disabled' : '')) + '>' + escape(dirty ? draft.itemMemo : original) + '</textarea></td>';
                            }
                            if (!c.join && c.name === 'receivinglocation') {
                                const value = draft && draft.locationId !== undefined ? draft.locationId : l.detail.locationId;
                                return '<td class="' + (draft && draft.locationId !== undefined ? 'dirty' : '') + '"><select aria-label="Receiving Location" data-location="' + s.id + ':' + l.id + '"' + (readOnly || (busy ? ' disabled' : '')) + '>' + options(data.locations || [], value) + '</select></td>';
                            }
                            if (c.name === 'custrecord_mi_open_issue') {
                                const value = draft && draft.openIssue !== undefined ? draft.openIssue : l.openIssueOriginal;
                                return '<td><select aria-label="Open Issue" data-issue="' + s.id + ':' + l.id + '"' + (readOnly || (busy ? ' disabled' : '')) + '>' + options(openIssueOptions,value) + '</select></td>';
                            }
                            if (c.name === 'custrecord_mi_qc_status') {
                                const value = draft && draft.qcStatus !== undefined ? draft.qcStatus : l.qcInitial;
                                return '<td><select aria-label="QC Status" data-qc="' + s.id + ':' + l.id + '"' + (readOnly || (busy ? ' disabled' : '')) + '>' + qcChoices(value) + '</select></td>';
                            }
                            return '<td>' + cell(l.cells[c.key]) + '</td>';
                        }).join('') + '</tr>';
                    });
                    const lineTotal = palletColumn ? palletTotal(s.lines, line => line.cells[palletColumn.key]) : 'Unavailable';
                    html += '</tbody>' + palletFooter(items, palletColumn, lineTotal, false) + '</table></div></td></tr>';
                }
            });
            html += '</tbody>';
            if (!shown.length) html += '<tbody><tr><td class="empty" colspan="' + (headers.length+1) + '">No matching shipments.</td></tr></tbody>';
            const visibleTotal = palletTotal(shown, shipment => shipment.cells.totalPallets);
            html += palletFooter(headers, headers.find(c => c.key === 'totalPallets'), visibleTotal, true);
            $('shipments').innerHTML = html; observePhotos();
            $('shipCount').textContent = shown.length;
            $('lineCount').textContent = shown.reduce((sum,s) => sum+s.lines.length,0);
            $('editCount').textContent = Object.keys(edits).length;
            setBusy(busy);
        }
        async function loadShipments() {
            const shipmentStatus = $('filter-shipment-status').value;
            if (shipmentStatus) return request('list', {shipmentStatus});
            const batches = await Promise.all(shipmentStatuses.map(status => request('list', {shipmentStatus:status})));
            const shipments = new Map();
            batches.forEach(batch => batch.shipments.forEach(shipment => shipments.set(shipment.id, shipment)));
            return Object.assign({}, batches[0], {shipments:Array.from(shipments.values()).sort((a,b) =>
                Number(a.id) - Number(b.id))});
        }
        async function load(discard, statusBeforeChange) {
            if (busy) return;
            if (discard && Object.keys(edits).length && !confirm('Discard pending changes and refresh?')) return;
            if (discard) edits = {};
            setBusy(true); message('Loading shipments…');
            try {
                data = await loadShipments(); photoLists.clear();
                defaultQcDrafts(); message(''); render();
            } catch(error) {
                if (statusBeforeChange !== undefined) $('filter-shipment-status').value = statusBeforeChange;
                message(error.message,true);
            }
            finally { setBusy(false); }
        }
        function options(list, value) {
            let html = '<option value="">Select</option>';
            if (value && !list.some(v => v.id === value)) html += '<option selected value="' + escape(value) + '">Unavailable (' + escape(value) + ')</option>';
            return html + list.map(v => '<option value="' + escape(v.id) + '"' + (v.id === value ? ' selected' : '') + '>' + escape(v.name) + '</option>').join('');
        }
        // Keep native inventory status IDs throughout editing, staging and POST.
        const controlledStatuses = [
            {id:'1', name:'Full Release', color:'#d4f2d9'},
            {id:'5', name:'Pending Release', color:'#ffffff'},
            {id:'6', name:'Deviation Hold', color:'#ffd6d6'},
            {id:'3', name:'Label Hold', color:'#fff1a8'},
            {id:'8', name:'Label Released', color:'#d5e9ff'},
            {id:'4', name:'Damage', color:'#ffdbb0'}
        ];
        function controlledStatus(id) {
            return controlledStatuses.find(s => s.id === String(id)) ||
                active.statuses.find(s => String(s.id) === String(id)) ||
                {name:id ? 'Status '+id : '—'};
        }
        function statusOptions(saved) {
            const available = controlledStatuses.filter(s => active.statuses.some(n => String(n.id) === s.id));
            const value = saved === undefined ? active.defaultStatus : String(saved || '');
            if (value && !available.some(s => s.id === value) && saved !== undefined) {
                available.push({id:value, name:controlledStatus(value).name});
            }
            const empty = available.some(s => s.id === value) ? '' : '<option value="">Select status</option>';
            return empty + available.map(s => '<option value="'+escape(s.id)+'"'+
                (s.id === value ? ' selected' : '')+' style="background-color:'+(s.color || '#fff')+'">'+escape(s.name)+'</option>').join('');
        }
        function paintStatus() {
            const field = $('inv-status');
            if (field) field.style.backgroundColor = controlledStatus(field.value).color || '#fff';
        }
        function assignmentRow(row) {
            const color = controlledStatus(row.status).color;
            return color ? '<tr class="controlled-row" style="--assignment-color:'+color+'">' : '<tr>';
        }
        function assignmentStatusLabel(id) {
            const label = controlledStatus(id).name;
            const native = active.statuses.find(s => String(s.id) === String(id));
            return native && native.name && native.name !== label ? label + ' (' + native.name + ')' : label;
        }
        function inventoryCell(column, row) {
            switch(column.name) {
                case 'internalid': return escape(active.inventory.id);
                case 'item': return escape(active.item);
                case 'location': return escape(active.location);
                case 'inventorynumber': return escape(row.number);
                case 'status': return escape(assignmentStatusLabel(row.status));
                case 'expirationdate': return escape(row.expiry);
                case 'quantity': return escape(row.quantity);
                default: return '—';
            }
        }
        function showDetail() {
const required = [
    ['inventorynumber','Number'],
    ['expirationdate','Expiration Date'],
    ['quantity','Quantity'],
    ['status','Inv Controlled Status']
];
const columns = active.columns.filter(c => c.name !== 'binnumber').map(c => c.name === 'status' ? {...c,label:'Inv Controlled Status'} : c);
            required.forEach(([name,label]) => { if (!columns.some(c => c.name === name)) columns.push({name,label}); });
            const label = (name,fallback) => escape((columns.find(c => c.name === name) || {}).label || fallback);
            const numberField = active.rules.lot || active.rules.serial ? '<label>' + label('inventorynumber','Serial/Lot Number') + '<input id="inv-number"></label>' : '';
            const expiryField = active.rules.lot ? '<label>' + label('expirationdate','Expiry Date') + '<input id="inv-expiry" type="date"></label>' : '';
            const binField = active.rules.bins ? '<label>' + label('binnumber','Bin') + '<select id="inv-bin">' + options(active.bins,'') + '</select></label>' : '';
            const statusField = active.rules.statuses && !active.readOnly ? '<label>' + label('status','Status') + '<select id="inv-status">' + statusOptions() + '</select></label>' : '';
            $('detailBody').innerHTML = '<div class="hint">' + (active.readOnly ? 'Shipment quantities use shipment units. Assignment quantities are shown as stored.' : 'Quantities in ' + escape(active.units.name || 'base units')) + '</div><div class="detail-summary"><div>Item<b>' + escape(active.item) + '</b></div><div>Qty Expected<b>' + active.expected + '</b></div><div>Qty Received<b>' + active.received + '</b></div><div>Maximum Quantity<b>' + active.max + '</b></div><div>Total Qty<b id="total"></b></div></div>' +
                '<div class="inv-entry">' + numberField + expiryField + statusField + '<label>' + label('quantity','Quantity') + '<input id="inv-qty" type="number" min="0" step="any"></label><button class="primary" id="addRow">Add Row</button></div>' +
                '<div class="inventory-wrap"><table><thead><tr>' + columns.map(c => '<th>' + escape(c.label) + '</th>').join('') + '<th></th></tr></thead><tbody>' + active.rows.map((row,i) => assignmentRow(row) + columns.map(c => '<td>' + inventoryCell(c,row) + '</td>').join('') + '<td><button data-edit="' + i + '">Edit</button> <button data-remove="' + i + '">Remove</button></td></tr>').join('') + '</tbody></table></div><div class="hint">Total Qty must not exceed Qty Expected − Qty Received. OK stages changes; Submit saves the shipment.</div><div id="detailError" class="error" role="alert"></div>';
            if (active.readOnly) {
                $('detailBody').querySelector('.inv-entry').remove();
                $('detailBody').querySelectorAll('.inventory-wrap tr').forEach(tr=>tr.lastElementChild.remove());
                $('detailBody').querySelector('.inventory-wrap + .hint').textContent='Inventory assignments are read-only.';
            }
            $('detailBody').querySelectorAll('button,input,select').forEach(control => control.disabled = active.readOnly);
            $('ok').disabled = active.readOnly;
            if ($('inv-status')) {
                $('inv-status').onchange = paintStatus;
                paintStatus();
            }
            active.editIndex = null;
            updateTotal();
        }
        function addInventoryRow() {
            const value = id => $(id) ? $(id).value.trim() : '';
            const row = {
    number: value('inv-number'),
    expiry: value('inv-expiry'),
    status: value('inv-status'),
    quantity: Number(value('inv-qty'))
};
            let error = '';
            if (!Number.isFinite(row.quantity) || row.quantity <= 0) error = 'Enter Quantity greater than zero.';
            if ((active.rules.lot || active.rules.serial) && !row.number) error = 'Enter Serial/Lot Number.';
         //   if (active.rules.bins && !row.bin) error = 'Select Bin.';
            if (active.rules.statuses && !row.status) error = 'Select Status.';
            if (active.rules.serial && row.quantity !== 1) error = 'Serial quantity must be 1.';
            if ($('inv-expiry') && !$('inv-expiry').checkValidity()) error = 'Enter a valid expiration date.';
            const otherRows = active.rows.filter((r,i) => i !== active.editIndex);
            const total = otherRows.reduce((sum,r) => sum+Number(r.quantity),0) + row.quantity;
            if (total-active.max > 0.00000001) error = 'Inventory detail quantity cannot be more than ' + active.max + '.';
            if (active.rules.serial && otherRows.some(r => r.number.toLowerCase() === row.number.toLowerCase())) error = 'This serial number already exists.';
            if (error) { $('detailError').textContent = error; return false; }
            const duplicate = active.rules.lot && active.editIndex === null ? active.rows.find(r => r.number.toLowerCase() === row.number.toLowerCase() && r.status === row.status && r.expiry === row.expiry) : null;
            if (duplicate) {
                if (!confirm('This lot number already exists. Click OK to merge and add the quantity.')) return;
                duplicate.quantity = Number(duplicate.quantity) + row.quantity;
            } else if (active.editIndex !== null) active.rows[active.editIndex] = row;
            else active.rows.push(row);
            showDetail();
            return true;
        }
        function updateTotal() { $('total').textContent = Math.round(active.rows.reduce((sum,r) => sum + (Number(r.quantity)||0),0)*1e8)/1e8; }
        function openDetail(shipmentId,lineId) {
            if (busy) return;
            const shipment = data.shipments.find(s => s.id === shipmentId);
            const line = shipment && shipment.lines.find(l => l.id === lineId);
            if (!line || !line.detail) { message('Inventory detail is not available. Refresh the page.',true); return; }
            const stored = line.detail;
            const draft = edits[key(shipmentId,lineId)];
            active = Object.assign({}, stored, {defaultStatus:qcInventory(line.qcInitial)||'5',readOnly:!shipment.editable,rows:JSON.parse(JSON.stringify(draft && draft.rows ? draft.rows : stored.inventory.rows))});
            showDetail(); $('modal').hidden = false; $('close').focus();
        }
        function closeDetail() { $('modal').hidden = true; active = null; }
        function stageDetail() {
            if (active.editIndex !== null && !addInventoryRow()) return;
            if (['inv-number','inv-expiry','inv-qty'].some(id => $(id) && $(id).value) || ($('inv-status') && $('inv-status').value && $('inv-status').value !== active.defaultStatus)) { $('detailError').textContent = 'Click Add Row / Update Row before OK, or clear the entry fields.'; return; }
            let total = 0; const serials = new Set();
            for (const row of active.rows) {
                const q = Number(row.quantity);
                let error = '';
                if (!Number.isFinite(q) || q <= 0) error = 'Enter a quantity greater than zero on every row.';
                if ((active.rules.lot || active.rules.serial) && !row.number.trim()) error = 'Enter each lot/serial number.';
              //  if (active.rules.bins && !row.bin) error = 'Select each bin.';
                if (active.rules.statuses && !row.status) error = 'Select each status.';
                if (active.rules.serial && (q !== 1 || serials.has(row.number.trim().toLowerCase()))) error = 'Use unique serial numbers with quantity 1.';
                serials.add(row.number.trim().toLowerCase()); total += q;
                if (error) { $('detailError').textContent = error; return false; }
            }
            if (total-active.max > 0.00000001) { $('detailError').textContent = 'Total inventory quantity cannot exceed ' + active.max + '.'; return; }
            const k = key(active.shipmentId,active.lineId);
            const draft = edits[k] || {shipmentId:active.shipmentId,lineId:active.lineId,itemId:active.itemId,poId:active.poId,inventoryId:active.inventory.id};
            if (JSON.stringify(active.rows) === JSON.stringify(active.inventory.rows)) { delete draft.rows; delete draft.snapshot; }
            else { draft.rows = active.rows; draft.snapshot = active.snapshot; }
            if (draft.rows !== undefined || draft.qcStatus !== undefined || draft.locationId !== undefined || draft.openIssue !== undefined || draft.itemMemo !== undefined || draft.labelInstructions !== undefined) edits[k] = draft;
            else delete edits[k];
            closeDetail(); render();
        }
        async function submit() {
            if (busy || !Object.keys(edits).length) return;
            setBusy(true); message('Validating and saving changes…');
            const groups = {};
            Object.values(edits).forEach(e => { if (!groups[e.shipmentId]) groups[e.shipmentId] = []; groups[e.shipmentId].push(e); });
            let saved = 0;
            try {
                for (const [shipmentId,lines] of Object.entries(groups)) {
                    const header = lines.find(l => l.lineId === 'header');
                    const payload = {shipmentId,lines:mergeChanges(lines.filter(l => l.lineId !== 'header'))};
                    const currentShipment=data.shipments.find(s=>String(s.id)===shipmentId);
                    payload.lines.forEach(change=>{
                        const l=currentShipment?.lines.find(x=>x.id===change.lineId);
                        if(l && l.qcEnabled && !l.qcOriginal && l.qcInitial && change.qcStatus===undefined){
                            change.qcOriginal=''; change.qcStatus=l.qcInitial;
                        }
                    });
                    if (header) headerEdits.forEach(config => {
                        if (header[config.key] !== undefined) {
                            payload[config.key] = header[config.key];
                            payload[config.original] = header[config.original];
                        }
                    });
                    await request('save', {}, payload);
                    lines.forEach(l => delete edits[key(shipmentId,l.lineId)]);
                    saved++;
                }
                data = await loadShipments(); photoLists.clear();
                defaultQcDrafts();
                message('Changes saved for ' + saved + ' shipment(s).');
            } catch(error) { message((saved ? saved + ' shipment(s) saved. ' : '') + error.message + ' Remaining drafts are retained. Refresh the page if the record changed.',true); }
            finally { setBusy(false); render(); }
        }
        $('filters').onsubmit = event => event.preventDefault();
        Object.keys(selected).forEach(name => {
            const input = $('filter-'+name);
            input.onfocus = () => showChoices(name,'');
            input.oninput = () => { if (!input.value) { selected[name] = ''; render(); } showChoices(name,input.value); };
            input.onkeydown = event => {
                if (event.key === 'Escape') { hideChoices(); input.value = selected[name]; }
                if (event.key === 'Enter') { event.preventDefault(); const choices = $('choices-'+name).querySelectorAll('button'); if (choices.length === 2) choices[1].click(); }
            };
            input.onblur = () => { input.value = selected[name]; };
        });
        document.addEventListener('click', event => { if (!event.target.closest('.filter-field')) hideChoices(); });
        $('refresh').onclick = () => load(true);
        $('filter-transit').onchange = render;
        let loadedStatus = 'inTransit';
        async function switchShipmentStatus() {
            await load(false, loadedStatus);
            loadedStatus = $('filter-shipment-status').value;
        }
        $('filter-shipment-status').onchange = switchShipmentStatus;
        $('clear').onclick = () => {
            Object.keys(selected).forEach(name => { selected[name] = ''; $('filter-'+name).value = ''; });
            $('filter-transit').value = '';
            hideChoices();
            $('filter-shipment-status').value = '';
            if (loadedStatus !== '') return switchShipmentStatus();
            render();
        };
        $('submit').onclick = submit;
        $('shipment-columns').onchange = event => {
            const key = event.target.dataset.column;
            if (!key) return;
            if (event.target.checked) hiddenColumns.delete(key);
            else hiddenColumns.add(key);
            render();
            const control = Array.from($('shipment-columns').querySelectorAll('input')).find(input => input.dataset.column === key);
            if (control) control.focus();
        };
        $('highlight-selected').onclick = () => {
            const shipments = selectedVisibleShipments();
            const remove = shipments.every(shipment => markedShipments.has(shipment.id));
            shipments.forEach(shipment => remove ? markedShipments.delete(shipment.id) : markedShipments.add(shipment.id));
            render();
        };
        $('export-selected').onclick = exportSelectedShipments;
        $('print-selected').onclick = printSelectedShipments;
        $('shipments').onchange = event => {
            const selectedId = event.target.dataset.selectShipment;
            if (selectedId) {
                if (event.target.checked) selectedShipments.add(selectedId);
                else selectedShipments.delete(selectedId);
                updateShipmentActions();
                return;
            }
            if (event.target.dataset.header) {
                if (busy) return;
                const shipmentId = event.target.dataset.shipment;
                const config = headerEdits.find(config => config.key === event.target.dataset.header);
                if (!config) return;
                const shipment = data.shipments.find(s => s.id === shipmentId);
                const column = data.columns.find(c => !c.join && c.name === config.field);
                const original = ((shipment.cells[column.key] || [])[0] || {})[config.date ? 'isoDate' : 'value'] || '';
                const k = key(shipmentId,'header');
                const draft = edits[k] || {shipmentId,lineId:'header'};
                if (event.target.value === original) { delete draft[config.key]; delete draft[config.original]; }
                else { draft[config.key] = event.target.value; draft[config.original] = original; }
                if (headerEdits.some(config => draft[config.key] !== undefined)) edits[k] = draft;
                else delete edits[k];
                render();
                return;
            }
            const isStatus = !!event.target.dataset.qc;
            const isIssue = !!event.target.dataset.issue;
            const isLabelInstructions = !!event.target.dataset.labelInstructions;
            const isItemMemo = !!event.target.dataset.itemMemo;
            const target = event.target.dataset.labelInstructions || event.target.dataset.itemMemo || event.target.dataset.qc || event.target.dataset.location || event.target.dataset.issue;
            if (!target || busy) return;
            const [shipmentId,lineId] = target.split(':');
            const shipment = data.shipments.find(s => s.id === shipmentId);
            const line = shipment.lines.find(l => l.id === lineId);
            const selectedValue = event.target.value;
            shipment.lines.filter(l => l.id === line.id).forEach(l => {
                const k = key(shipmentId,l.id);
                const draft = edits[k] || {shipmentId,lineId:l.id,itemId:l.itemId,poId:l.poId,inventoryId:l.detail.inventory.id};
                const stageLocation = value => {
                    if (value === l.detail.locationId) { delete draft.locationId; delete draft.locationOriginal; }
                    else { draft.locationId = value; draft.locationOriginal = l.detail.locationId; }
                };
                if (isLabelInstructions) {
                    const column = data.columns.find(c => c.name === 'custrecord_mi_label_instructions');
                    const original = ((l.cells[column.key] || [])[0] || {}).value || '';
                    const desired = selectedValue === (original || l.purchaseMemo) ? original : selectedValue;
                    if (desired === original) { delete draft.labelInstructions; delete draft.labelInstructionsOriginal; }
                    else { draft.labelInstructions = desired; draft.labelInstructionsOriginal = original; }
                } else if (isItemMemo) {
                    const column = data.columns.find(c => c.name === 'custrecord_mi_ibs_item_memo');
                    const original = ((l.cells[column.key] || [])[0] || {}).value || '';
                    if (selectedValue === original) { delete draft.itemMemo; delete draft.itemMemoOriginal; }
                    else { draft.itemMemo = selectedValue; draft.itemMemoOriginal = original; }
                } else if (isIssue) {
                    if (selectedValue === l.openIssueOriginal) { delete draft.openIssue; delete draft.openIssueOriginal; }
                    else { draft.openIssue = selectedValue; draft.openIssueOriginal = l.openIssueOriginal; }
                } else if (isStatus) {
                    applyQc(l,draft,selectedValue);
                    if (selectedValue === '2') stageLocation('435');
                } else {
                    stageLocation(selectedValue);
                }
                if (draft.rows !== undefined || draft.qcStatus !== undefined || draft.locationId !== undefined || draft.openIssue !== undefined || draft.itemMemo !== undefined || draft.labelInstructions !== undefined) edits[k] = draft;
                else delete edits[k];
            });
            render();
        };
        const camera=document.createElement('dialog');
        camera.id='cameraDialog';
        camera.innerHTML='<div class="pic-head"><strong></strong><button type="button" aria-label="Close photos">×</button></div>'+
            '<video autoplay muted playsinline hidden></video><div class="pic-tools"><button type="button" id="takePhoto">Start camera</button><button type="button" id="pickPhoto">Choose photos</button></div>'+
            '<input type="file" accept="image/*" multiple hidden><p role="status"></p><div class="pic-grid"></div>'+
            '<div class="pic-tools"><button type="button" id="attachPhotos" disabled>Save photos</button><button type="button" id="donePhotos">Done</button></div>';
        document.body.append(camera);
        const picker=camera.querySelector('input'), video=camera.querySelector('video'), notice=camera.querySelector('[role=status]'),grid=camera.querySelector('.pic-grid');
        const take=$('takePhoto'),choose=$('pickPhoto'),attach=$('attachPhotos'),done=$('donePhotos');
        let ctx=null,working=false;
        // Fetch only visible image cells, using the same scoped reads as the gallery.
        const photoLists=new Map(),photoSources=new Map(),photoQueue=[];
        let activePhotos=0;
        function schedulePhoto(job){
            return new Promise((resolve,reject)=>{
                photoQueue.push(()=>{activePhotos++;Promise.resolve().then(job).then(resolve,reject).finally(()=>{
                    activePhotos--;if(photoQueue.length)photoQueue.shift()();
                });});
                if(activePhotos<4)photoQueue.shift()();
            });
        }
        function storedPhoto(params,fileId){
            const cacheKey=params.shipmentId+':'+params.lineId+':'+fileId;
            if(!photoSources.has(cacheKey)){
                const src=request('photoRead',{...params,fileId}).then(jpeg=>'data:image/jpeg;base64,'+jpeg)
                    .catch(e=>{photoSources.delete(cacheKey);throw e;});
                photoSources.set(cacheKey,src);
                if(photoSources.size>60)photoSources.delete(photoSources.keys().next().value);
            }
            return photoSources.get(cacheKey);
        }
        function photoCell(values,k,editable){
            return '<td class="mi-photo-cell">'+cell(values)+'<div class="mi-uploaded" data-saved-key="'+escape(k)+'"></div>'+photoButton(k,editable)+'</td>';
        }
        const previewObserver=new IntersectionObserver(entries=>{
            for(const {target, isIntersecting} of entries){
                if(!isIntersecting)continue;
                previewObserver.unobserve(target);
                if(target.dataset.savedKey)paintPhotos(target);
                else schedulePhoto(async()=>{
                    if(!target.isConnected)return;
                    const [shipmentId,line]=target.dataset.photoKey.split(':');
                    const src=await storedPhoto({shipmentId,lineId:line==='container'?'':line},target.dataset.fileId);
                    if(!target.isConnected)return;
                    const img=new Image();img.alt=target.title;img.src=src;
                    target.replaceChildren(img);
                    target.onclick=()=>{
                        $('largeImage').src=src;$('imageModal').hidden=false;$('closeImage').focus();
                    };
                }).catch(()=>{target.textContent='—';target.title='Photo unavailable';});
            }
        },{rootMargin:'150px 300px'});
        async function paintPhotos(slot){
            const k=slot.dataset.savedKey,[shipmentId,line]=k.split(':');
            const params={shipmentId,lineId:line==='container'?'':line};
            const version=slot.version=(slot.version||0)+1;
            try{
                if(!photoLists.has(k)){
                    const query=schedulePhoto(()=>slot.isConnected?request('photoList',params):null);
                    photoLists.set(k,query);
                    query.then(ids=>{if(!ids&&photoLists.get(k)===query)photoLists.delete(k);},()=>photoLists.delete(k));
                }
                const ids=await photoLists.get(k);
                if(!slot.isConnected||slot.version!==version)return;
                if(!ids){previewObserver.observe(slot);return;}
                slot.replaceChildren();
                slot.parentElement.querySelectorAll('.hint').forEach(h=>h.hidden=ids.length>0);
                const cameraBtn=slot.parentElement.querySelector('[data-camera]');
                cameraBtn.querySelector('.mi-photo-count')?.remove();
                if(!ids.length)return;
                const count=document.createElement('span');
                count.className='mi-photo-count';count.textContent=String(ids.length);
                cameraBtn.append(count);cameraBtn.title='Open gallery ('+ids.length+')';
                for(const fileId of ids.slice().reverse()){
                    const b=document.createElement('button');
                    b.type='button';b.dataset.fileId=fileId;b.dataset.photoKey=k;
                    b.title=(line==='container'?'Container':'Item')+' photo '+fileId;
                    b.setAttribute('aria-label',b.title);b.textContent='…';
                    slot.append(b);previewObserver.observe(b);
                }
            }catch(e){if(slot.isConnected&&slot.version===version)slot.textContent='Photos unavailable';}
        }
        function observePhotos(){
            previewObserver.disconnect();
            $('shipments').querySelectorAll('[data-saved-key]').forEach(e=>previewObserver.observe(e));
        }
        function refreshPhotos(session,ids){
            const k=key(session.params.shipmentId,session.params.lineId||'container');
            if(ids)photoLists.set(k,Promise.resolve(ids));else photoLists.delete(k);
            for(const slot of $('shipments').querySelectorAll('[data-saved-key]')){
                if(slot.dataset.savedKey===k)paintPhotos(slot);
            }
        }
        function photoButton(k,editable) {
            return '<div class="photo-controls"><button type="button" data-camera="'+escape(k)+'" title="Photos" aria-label="'+(k.endsWith(':container')?'Container':'Item')+' photos" data-can-add="'+(editable?'1':'0')+'"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M3 6h5l2-3h4l2 3h5v15H3z"/><circle cx="12" cy="13" r="4"/></svg></button></div>';
        }
        function stopCamera(){ if(video.srcObject)video.srcObject.getTracks().forEach(t=>t.stop());video.srcObject=null;video.hidden=true;take.textContent='Start camera'; }
        function lock(v){
            working=v;
            take.disabled=choose.disabled=done.disabled=camera.querySelector('button').disabled=v;
            grid.querySelectorAll('button').forEach(b=>b.disabled=v);
            attach.disabled=v||!ctx.pending.length;
            attach.textContent='Save photos'+(ctx.pending.length?' ('+ctx.pending.length+')':'');
        }
        function savedControls(tile,fileId){
            if(choose.hidden)return;
            const remove=document.createElement('button'),replace=document.createElement('button');
            remove.type=replace.type='button';
            remove.textContent='Remove';replace.textContent='Replace';
            remove.onclick=async()=>{
                if(working||!confirm('Remove this photo from the shipment? The original file will stay in the File Cabinet.'))return;
                lock(true);
                try{
                    await request('removePhoto',{}, {...ctx.params,fileId});
                    refreshPhotos(ctx);tile.remove();notice.textContent='Photo removed from this shipment.';
                }catch(e){notice.textContent=e.message;}
                finally{lock(false);}
            };
            replace.onclick=()=>{
                if(working)return;
                const input=document.createElement('input'),session=ctx;
                input.type='file';input.accept='image/*';
                input.onchange=async()=>{
                    if(ctx!==session||working||!input.files.length)return;
                    lock(true);
                    try{
                        await stageFile(input.files[0],{tile,fileId});
                        tile.hidden=true;
                        notice.textContent='Review the replacement, then save photos.';
                    }catch(e){notice.textContent=e.message;}
                    finally{lock(false);}
                };
                input.click();
            };
            tile.append(replace,remove);
        }
        function card(src,label,entry,fileId){
            const tile=document.createElement('div'),img=new Image(),cap=document.createElement('span');
            img.src=src;img.alt=label;img.onclick=()=>img.classList.toggle('zoom');
            cap.textContent=label;tile.append(img,cap);
            if(entry){
                const remove=document.createElement('button');remove.type='button';remove.textContent='Remove';
                remove.onclick=()=>{if(!working){if(entry.old)entry.old.tile.hidden=false;ctx.pending=ctx.pending.filter(x=>x!==entry);tile.remove();lock(false);}};
                tile.append(remove);entry.tile=tile;
                if(entry.old)remove.textContent='Cancel replacement';
            }else savedControls(tile,fileId);
            grid.prepend(tile);
        }
        function closePhotos(e){
            if(e)e.preventDefault();
            if(working||ctx.pending.length&&!confirm('Discard unsaved photos?'))return;
            stopCamera();camera.close();ctx=null;grid.replaceChildren();
        }
        done.onclick=camera.querySelector('button').onclick=camera.oncancel=closePhotos;
        window.addEventListener('pagehide',stopCamera);
        async function openCamera(k,canAdd){
            const [shipmentId,line]=k.split(':'),lineId=line==='container'?'':line;
            const s=data.shipments.find(x=>String(x.id)===shipmentId);
            const session=ctx={params:{shipmentId,lineId},pending:[]};
            camera.querySelector('strong').textContent=(lineId?'Item line '+lineId:'Container')+' photos · '+shipmentId;
            choose.hidden=take.hidden=attach.hidden=!canAdd||!s||!s.editable;
            grid.replaceChildren();notice.textContent='Loading photos…';lock(false);camera.showModal();
            try{
                const ids=await request('photoList',session.params);
                if(ctx!==session)return;
                refreshPhotos(session,ids);
                notice.textContent=ids.length?ids.length+' in gallery':'No photos saved yet.';
                for(const fileId of ids){
                    if(ctx!==session)return;
                    try{
                        const src=await storedPhoto(session.params,fileId);
                        if(ctx===session)card(src,'Saved',null,fileId);
                    }catch(e){
                        if(ctx===session){
                            const tile=document.createElement('div');tile.textContent='Photo unavailable';
                            savedControls(tile,fileId);grid.append(tile);
                        }
                    }
                }
            }catch(e){if(ctx===session)notice.textContent='Could not load photos. '+e.message;}
        }
        function stagePhoto(image,width,height,old){
            const canvas=document.createElement('canvas'),scale=Math.min(1,1600/Math.max(width,height));
            canvas.width=Math.max(1,Math.round(width*scale));canvas.height=Math.max(1,Math.round(height*scale));
            const g=canvas.getContext('2d');g.fillStyle='#fff';g.fillRect(0,0,canvas.width,canvas.height);g.drawImage(image,0,0,canvas.width,canvas.height);
            let src=canvas.toDataURL('image/jpeg',0.84);
            if(src.length>1500000)src=canvas.toDataURL('image/jpeg',0.58);
            if(src.length>1500000)throw Error('Photo too large. Choose a smaller image.');
            const token=Array.from(window.crypto.getRandomValues(new Uint8Array(16)),x=>x.toString(16).padStart(2,'0')).join('');
            const entry={token,old,jpeg:src.split(',')[1]};
            ctx.pending.push(entry);card(src,old?'Replacement':'Ready',entry);notice.textContent='Review your photos, then save them.';
        }
        take.onclick=async()=>{
            const current=ctx;
            try{
                if(video.srcObject){if(video.videoWidth)stagePhoto(video,video.videoWidth,video.videoHeight);lock(false);return;}
                const stream=await navigator.mediaDevices.getUserMedia({video:{facingMode:{ideal:'environment'}},audio:false});
                if(ctx!==current){stream.getTracks().forEach(t=>t.stop());return;}
                video.srcObject=stream;video.hidden=false;take.textContent='Capture';notice.textContent='Capture as many photos as needed.';
            }catch(e){notice.textContent='Camera unavailable. Choose photos or allow camera access.';}
        };
        choose.onclick=()=>picker.click();
        async function stageFile(f,old){
            if(!f.type.startsWith('image/')||f.type==='image/svg+xml')throw Error('Choose a photo.');
            const src=URL.createObjectURL(f);
            try{
                const img=new Image();img.src=src;await img.decode();stagePhoto(img,img.naturalWidth,img.naturalHeight,old);
            }finally{URL.revokeObjectURL(src);}
        }
        picker.onchange=async()=>{
            const files=Array.from(picker.files);picker.value='';lock(true);let failed=0;
            for(const f of files){try{await stageFile(f);}catch(_){failed++;}}
            if(failed)notice.textContent=failed+' image(s) could not be read. Try a JPEG or PNG.';
            lock(false);
        };
        attach.onclick=async()=>{
            stopCamera();lock(true);let count=0;const total=ctx.pending.length;
            try{
                while(ctx.pending.length){
                    const entry=ctx.pending[0];notice.textContent='Saving '+(count+1)+' of '+total+'…';
                    const result=await request('attachPhoto',{}, {...ctx.params,replaceId:entry.old?.fileId,token:entry.token,jpeg:entry.jpeg});
                    photoSources.set(ctx.params.shipmentId+':'+ctx.params.lineId+':'+result.fileId,Promise.resolve(entry.tile.querySelector('img').src));
                    ctx.pending.shift();count++;
                    if(entry.old)entry.old.tile.remove();
                    entry.tile.querySelector('span').textContent='Saved';
                    entry.tile.querySelector('button').remove();
                    savedControls(entry.tile,result.fileId);
                }
                notice.textContent=count+' saved in the shipment gallery.';
            }catch(e){notice.textContent=count+' saved. '+e.message;}
            finally{if(count)refreshPhotos(ctx);lock(false);}
        };
        async function reviewReceipt(shipmentId) {
            if(Object.values(edits).some(x=>String(x.shipmentId)===shipmentId)){
                message('Submit pending changes for this shipment before receiving.',true);
                return;
            }
            const dialog=document.createElement('dialog');
            dialog.className='receive-dialog';
            dialog.setAttribute('aria-label','Receive shipment');
            document.body.appendChild(dialog);
            let posting=false;
            dialog.oncancel=e=>{if(posting)e.preventDefault();};
            dialog.onclose=()=>dialog.remove();
            dialog.innerHTML='<h2>Receive shipment</h2><p>Checking saved inventory details…</p>';
            dialog.showModal();
            setBusy(true);
            try{
                const {plan,token}=await request('previewReceipt',{}, {shipmentId});
                if(!dialog.open)return;
                const rows=plan.lines.map(row=>{
                    const lots=row.lots.map((a,i)=>{
                        const status=controlledStatuses.find(x=>x.id===(row.originalLots?.[i]?.status||a.status));
                        const target=row.problem?'':({'1':'Good','4':'Damaged','5':'Inspection','6':'Deviation','7':'Expire','8':'Label'})[a.status];
                        return escape([a.lot,a.qty+' base units',status?.name || (a.status?'Status '+a.status:''),target && 'Receipt '+target,!row.problem && row.binNames?.[i],a.expiry].filter(Boolean).join(' · '));
                    }).join('<br>');
                    return '<tr><td>'+escape(row.item)+'<br>'+escape(row.po)+'</td><td>'+escape(row.location)+
                        '</td><td>'+escape(row.remaining+' '+row.unit)+'</td><td>'+(lots||'—')+'</td><td class="'+(row.problem?'receive-alert':'')+'">'+
                        escape(row.problem||(row.remaining?'Ready':'Complete'))+'</td></tr>';
                }).join('');
                dialog.innerHTML='<h2>Receive '+escape(plan.shipment)+'</h2><p>Container '+escape(plan.container||'—')+' &nbsp; · &nbsp; Receipt date '+escape(plan.date)+'</p>'+
                    '<div class="receive-table"><table><thead><tr><th>Item / PO</th><th>Location</th><th>Remaining</th><th>Inventory assignments</th><th>Check</th></tr></thead><tbody>'+rows+'</tbody></table></div>'+
                    (plan.ready?'<p>Confirming will receive all remaining quantities and update inventory immediately.</p>':
                    '<p class="receive-alert">'+(plan.lines.some(x=>x.problem)?'Review the flagged locations, assignments and inventory statuses before receiving. Partial receipts are disabled.':'No quantity remains to receive.')+'</p>')+
                    '<div class="receive-actions"><button type="button">Cancel</button><button type="button" class="receive-post" '+(plan.ready?'':'disabled')+'>Confirm Receive</button></div>';
                const [cancel,confirmButton]=dialog.querySelectorAll('button');
                cancel.onclick=()=>dialog.close();
                confirmButton.onclick=async()=>{
                    if(posting||!plan.ready)return;
                    posting=true;
                    cancel.disabled=confirmButton.disabled=true;
                    confirmButton.textContent='Receiving…';
                    setBusy(true);
                    try{
                        const result=await request('confirmReceipt',{}, {shipmentId,token});
                        const note=plan.shipment+' · '+(result.receipts.length?'Item receipt '+result.receipts.join(', '):
                            'Receiving submitted (reference '+result.reference+'). Check Related Transactions for the receipt before taking further action.');
                        setBusy(false);
                        await load(false);
                        message(note+($('message').className==='error'?' Refresh failed. Reload the list.':''),false);
                        dialog.close();
                    }catch(e){
                        dialog.innerHTML='<h2>Check receipt status</h2><p>'+escape(e.message)+'</p><p>Check Related Transactions before trying again.</p><button>Close</button>';
                        dialog.querySelector('button').onclick=()=>dialog.close();
                    }finally{posting=false;setBusy(false);}
                };
            }catch(e){
                dialog.close();
                message(e.message,true);
            }finally{setBusy(false);}
        }
        $('shipments').onclick = event => {
            const button = event.target.closest('button');
            if (button && !busy) {
                if(button.dataset.receive){reviewReceipt(button.dataset.receive);return;}
                if (button.dataset.camera) openCamera(button.dataset.camera,button.dataset.canAdd==='1');

                if (button.dataset.expand) { const id = button.dataset.expand; expanded.has(id) ? expanded.delete(id) : expanded.add(id); render(); }
                if (button.dataset.detail) { const ids = button.dataset.detail.split(':'); openDetail(ids[0],ids[1]); }
            }
            if (event.target.dataset.image) { $('largeImage').src = event.target.dataset.image; $('imageModal').hidden = false; $('closeImage').focus(); }
        };
        $('detailBody').onclick = event => {
            if (event.target.id === 'addRow') addInventoryRow();
            if (event.target.dataset.remove !== undefined) { active.rows.splice(Number(event.target.dataset.remove),1); showDetail(); }
            if (event.target.dataset.edit !== undefined) {
                active.editIndex = Number(event.target.dataset.edit); const row = active.rows[active.editIndex];
                [['inv-number','number'],['inv-expiry','expiry'],['inv-status','status'],['inv-qty','quantity']].forEach(([id,field]) => { if ($(id)) $(id).value = row[field]; });
                if ($('inv-status')) {
                    $('inv-status').innerHTML = statusOptions(row.status || '');
                    paintStatus();
                }
                $('addRow').textContent = 'Update Row';
            }
        };
        $('close').onclick = closeDetail; $('cancel').onclick = closeDetail; $('ok').onclick = stageDetail;
        $('closeImage').onclick = () => $('imageModal').hidden = true;
        document.onkeydown = event => {
            if (event.key === 'Escape') { if (!$('imageModal').hidden) $('imageModal').hidden = true; else if (!$('modal').hidden) closeDetail(); }
        };
        window.onbeforeunload = event => { if (working || ctx?.pending.length || Object.keys(edits).length) { event.preventDefault(); event.returnValue = ''; } };
        load(false);
    }

    return {onRequest};
});