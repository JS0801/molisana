/**
 * @NApiVersion 2.1
 * @NModuleScope SameAccount
 */
define([],()=>{
    function init(){
        const e=document.getElementById('miPhotoStart');
        if(e)e.textContent='Photo queue ready';
        else setTimeout(init,500);
    }
    if(window===window.top && location.search.includes('id=3050'))setTimeout(init,100);
    return {pageInit:()=>{}};
});
