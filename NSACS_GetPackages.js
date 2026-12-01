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
                var tranid = parseInt(params.tranid);
                var ObjDetail = {};

                log.debug('tranid', tranid);


                if (tranid > 0) {

                    var itemLookup = search.lookupFields({
                        type: record.Type.ITEM_FULFILLMENT,
                        id: tranid,
                        columns: ['entity']
                    });

                    var entityId = itemLookup.entity[0].value;
                    log.debug('entityId', entityId);

                    var shipCarrier = '';
                    if (entityId > 0) {
                        var itemLookup = search.lookupFields({
                            type: record.Type.CUSTOMER,
                            id: entityId,
                            columns: ['custentity_mi_shipping_provider_cust']
                        });

                        log.debug('itemLookup', itemLookup.custentity_mi_shipping_provider_cust.length);
                        if (itemLookup.custentity_mi_shipping_provider_cust.length > 0) {
                            shipCarrier = itemLookup.custentity_mi_shipping_provider_cust[0].text;
                        }
                        log.debug('shipCarrier', shipCarrier);
                    }

                    var customrecordhj_tc_package_contentsSearchObj = search.create({
                        type: "customrecordhj_tc_package_contents",
                        filters:
                            [
                                ["custrecord_hj_packagecontents_sublist", "anyof", tranid]
                            ],
                        columns:
                            [
                                search.createColumn({ name: "custrecordhj_pkg_desc", label: "Package Contents" }),
                                search.createColumn({ name: "custrecordhj_ucc", label: "UCC-128" })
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
                        /*
                        resultObj.push({
                            'pkgUcc': pkgUcc,
                            'pkgContents': pkgContents
                        });
                        */
                        resultObj.push(
                            pkgUcc
                        );
                    }
                    ObjDetail.contents = resultObj;
                    log.debug('resultObj', resultObj);


                    var strReturn = "<#list" + JSON.stringify(ObjDetail) + " as ObjDetail/>";
                    var ObjDetail = "<#assign ObjDetail= " + JSON.stringify(resultObj) + "/> <#assign ShipObj= " + JSON.stringify(shipCarrier) + "/>";
                    log.debug('ObjDetail', ObjDetail);
                    context.response.writeLine(ObjDetail);

                    /*WORKING
                    var strReturn = JSON.stringify(ObjDetail);
                    var ObjDetail = strReturn;
                    log.debug('ObjDetail', ObjDetail);
                    context.response.writeLine("<#assign ObjDetail=" + JSON.stringify(ObjDetail) + " />" );*/
                }

            } catch (ex) {
                log.error('catch onrequest', ex);
            }
        }

        return {
            onRequest: onRequest
        };

    });
