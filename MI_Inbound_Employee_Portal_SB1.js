/**
 * @NApiVersion 2.1
 * @NScriptType Portlet
 *
 * HTML dashboard portlet. Uses the current employee's portal access list.
 * Internal links only; no custom login, password, secret or session token.
 */
define(['N/runtime', 'N/search', 'N/url', 'N/log'], (runtime, search, url, log) => {
    const ACCESS_FIELD = 'custentity_external_portal_access';
    const LOGO = 'https://4975346-sb1.app.netsuite.com/core/media/media.nl?id=4770&c=4975346_SB1&h=sGvHCgrcrHMJzoZjmKF-9Og7Y_nEEncIbLigVYoLtPhS1CXd';
    // Script/deployment values match the supplied login portal URLs.
    const TOOLS = [
        {access:'1', scriptId:2107, title:'Item Inventory Dashboard', description:'Live inventory and availability.', icon:'inventory', color:'inv'},
        {access:'2', scriptId:2311, title:'Price Change Tool', description:'Propose and review item price updates in a guided workflow.', icon:'price', color:'price'},
        {access:'3', scriptId:2108, title:'MI Reorder Tool (Admin)', description:'Analyze reorder points and create replenishment plans.', icon:'reorder', color:'reorder'},
        {access:'4', scriptId:2108, params:{type:'4'}, title:'MI Reorder Tool (Basic)', description:'Analyze reorder points and create replenishment plans.', icon:'reorder', color:'reorder'},
        {access:'5', scriptId:2313, title:'Planned PO Approval (Admin)', description:'Review and approve planned purchase orders.', icon:'po', color:'po'},
        {access:'6', scriptId:2520, title:'Planned PO Approval (Basic)', description:'Review and approve planned purchase orders.', icon:'po', color:'po'},
        {access:'7', scriptId:2644, title:'Item Availability Tool', description:'Check available-to-promise, on-order, and committed status by item.', icon:'inventory', color:'inv'},
        {access:'8', scriptId:3597, title:'Vendor Bill Approval', description:'Review, approve or reject pending vendor bills.', icon:'bill', color:'bill'},
        {access:'9', scriptId:3495, title:'Inbound Shipment Receipt Validation (Admin)', description:'Review shipments and validate inventory details.', icon:'bill', color:'inv'},
        {access:'11', scriptId:4162, title:'Inbound Shipment Receipt Validation (Regular)', description:'Review inbound shipments and update assigned fields.', icon:'bill', color:'inv'},
        {access:'10', scriptId:3921, title:'AR Dashboard', description:'View invoice details, outstanding balances, and accounts receivable information.', icon:'bill', color:'bill'}

    ];
    const esc = value => String(value == null ? '' : value).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
    const paths = {
        inventory:'<rect x="3" y="4" width="18" height="14" rx="2"/><path d="M3 9h18M8 13h4"/>',
        price:'<path d="M4 12a8 8 0 1 0 16 0M12 6v12M9 9h6M9 15h6"/>',
        reorder:'<path d="M4 7h16M4 12h10M4 17h7"/><circle cx="18" cy="12" r="3"/>',
        po:'<rect x="4" y="3" width="16" height="18" rx="2"/><path d="M8 7h8M8 11h8M8 15h5"/>',
        bill:'<rect x="4" y="3" width="16" height="18" rx="2"/><path d="M8 8h8M8 12h4M9 16.5l2 2 4-4"/>'
    };
    function accessSet(value) {
        const values = Array.isArray(value) ? value : String(value || '').split(/[\u0005,]/);
        return new Set(values.map(v => String(v && typeof v === 'object' ? v.value : v).trim()).filter(Boolean));
    }
    function tile(tool) {
        try {
            const href = url.resolveScript({scriptId:tool.scriptId, deploymentId:1, returnExternalUrl:false, params:tool.params || {}});
            return '<a class="mi-tool" href="' + esc(href) + '" target="_blank" rel="noopener noreferrer">' +
                '<div class="mi-hero mi-' + tool.color + '"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' + paths[tool.icon] + '</svg></div>' +
                '<div class="mi-body"><p class="mi-title">' + esc(tool.title) + '</p><p class="mi-desc">' + esc(tool.description) + '</p></div></a>';
        } catch (error) {
            log.error({title:'Portal tile URL: ' + tool.title, details:error});
            return '<div class="mi-tool mi-unavailable"><div class="mi-body"><p class="mi-title">' + esc(tool.title) + '</p><p class="mi-desc">This tool is unavailable. Contact your administrator.</p></div></div>';
        }
    }
    function render(context) {
        context.portlet.title = 'Molisana Portal';
        const user = runtime.getCurrentUser();
        let content;
        try {
            const employee = search.lookupFields({type:search.Type.EMPLOYEE, id:user.id, columns:[ACCESS_FIELD]});
            const allowed = accessSet(employee[ACCESS_FIELD]);
            const tools = TOOLS.filter(tool => allowed.has(tool.access));
            content = tools.length ? '<div class="mi-grid">' + tools.map(tile).join('') + '</div>' : '<p class="mi-empty">No portal tools are assigned to your employee profile.</p>';
        } catch (error) {
            log.error({title:'Portal employee access lookup', details:error});
            content = '<p class="mi-empty">Unable to read your employee portal access. Contact your administrator.</p>';
        }
        // Scope every style to this portlet; do not alter NetSuite dashboard styles.
        context.portlet.html = `<style>
.mi-portal{background:#fff;color:#111;padding:18px;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Arial,sans-serif}
.mi-portal *{box-sizing:border-box}.mi-portal .mi-header{display:flex;align-items:center;gap:18px;margin-bottom:22px;flex-wrap:wrap}
.mi-portal .mi-logo{width:120px;height:auto;display:block}.mi-portal .mi-welcome{color:#475569;font-size:14px;font-weight:700;margin:0}
.mi-portal .mi-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(240px,100%),1fr));gap:18px}
.mi-portal .mi-tool{display:block;background:#fff;border:1px solid #e5e7eb;border-radius:16px;overflow:hidden;box-shadow:0 4px 14px rgba(15,23,42,.08);text-decoration:none;color:inherit;transition:transform .12s ease,box-shadow .12s ease}
.mi-portal a.mi-tool:hover{transform:translateY(-3px);box-shadow:0 10px 22px rgba(15,23,42,.14);text-decoration:none}
.mi-portal a.mi-tool:focus-visible{outline:3px solid #0b5cff;outline-offset:3px}
.mi-portal .mi-hero{height:120px;display:flex;align-items:center;justify-content:center}
.mi-portal .mi-inv{background:linear-gradient(135deg,#e0f2fe,#f0f9ff)}.mi-portal .mi-price{background:linear-gradient(135deg,#fee2e2,#fff1f2)}
.mi-portal .mi-reorder{background:linear-gradient(135deg,#dcfce7,#f0fdf4)}.mi-portal .mi-po{background:linear-gradient(135deg,#ede9fe,#f5f3ff)}.mi-portal .mi-bill{background:linear-gradient(135deg,#ffedd5,#fff7ed)}
.mi-portal .mi-hero svg{width:84px;height:84px;color:#0b5cff}.mi-portal .mi-body{padding:14px 16px 16px}
.mi-portal .mi-title{font-size:16px;font-weight:800;margin:0 0 6px;color:#0f172a;line-height:1.35}.mi-portal .mi-desc{font-size:13px;color:#475569;margin:0;line-height:1.45}
.mi-portal .mi-empty{color:#475569;padding:20px 0;margin:0}.mi-portal .mi-unavailable{opacity:.7}
</style><div class="mi-portal"><div class="mi-header"><img class="mi-logo" src="${esc(LOGO)}" alt="Molisana"><p class="mi-welcome">Welcome${user.name ? ', ' + esc(user.name) : ''}</p></div>${content}</div>`;
    }
    return {render};
});
