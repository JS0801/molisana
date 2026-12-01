/**
 * @NApiVersion 2.x
 * @NScriptType Suitelet
 * @NModuleScope SameAccount
 */
 define(['N/search', 'N/record'],

 function (search, record) {

     /**
      * Definition of the Suitelet script trigger point.
      *
      * @param {Object} context
      * @param {ServerRequest} context.request - Encapsulation of the incoming request
      * @param {ServerResponse} context.response - Encapsulation of the Suitelet response
      * @Since 2015.2
      */
     function onRequest(context) {

         try {

             var params = context.request.parameters;
             var tranid = params.tranid;
             var ObjDetail = {};

             log.debug('tranid', tranid);

             if (tranid > 0) {
                 var customrecordhj_tc_package_contentsSearchObj = search.create({
                     type: "customrecordhj_tc_package_contents",
                     filters:
                         [
                             ["custrecordhj_ucc", "is", tranid]
                         ],
                     columns:
                         [
                             search.createColumn({ name: "custrecordhj_pkg_desc", label: "Package Contents" }),
                             search.createColumn({ name: "custrecordhj_ucc", label: "UCC-128" }),
                             search.createColumn({
                                 name: "custrecordhj_tc_pkgcontents_lineitemqtyd",
                                 join: "CUSTRECORDHJ_TC_PKGCONT_LINEITEMPARENT",
                                 label: "Quantity"
                             })
                         ]
                 });

                 var searchResultCount = customrecordhj_tc_package_contentsSearchObj.runPaged().count;
                 log.debug('searchResultCount', searchResultCount);
                 var searchResSetObj = customrecordhj_tc_package_contentsSearchObj.run().getRange(0, 1000);

                 var resultObj = [];
                 for (var i = 0; i < searchResSetObj.length; i++) {
                     log.debug('i', i);
                     var pkgContents = searchResSetObj[i].getValue({
                         name: 'custrecordhj_pkg_desc'
                     });

                     var pkgUcc = searchResSetObj[i].getValue({
                         name: 'custrecordhj_ucc'
                     });

                     var pkgQty = searchResSetObj[i].getValue({
                         name: "custrecordhj_tc_pkgcontents_lineitemqtyd",
                         join: "CUSTRECORDHJ_TC_PKGCONT_LINEITEMPARENT",
                     });

                     ObjDetail.pkgContents = pkgContents;
                     ObjDetail.pkgUcc = pkgUcc;
                     ObjDetail.pkgQty = pkgQty;

                 }
                 log.debug('resultObj', resultObj);
           
                 var strReturn = "<#assign ObjDetail=" + JSON.stringify(ObjDetail) + " />";
                 log.debug('strReturn', strReturn);

                 context.response.writeLine(strReturn);
             }

         } catch (ex) {
             log.error('catch onrequest', ex);
         }
     }

     return {
         onRequest: onRequest
     };

 });
