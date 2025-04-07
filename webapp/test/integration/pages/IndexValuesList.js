sap.ui.define(['sap/fe/test/ListReport'], function(ListReport) {
    'use strict';

    var CustomPageDefinitions = {
        actions: {},
        assertions: {}
    };

    return new ListReport(
        {
            appId: 'com.sap.ntt4law.r2r.rates.indexvaluesrates',
            componentId: 'IndexValuesList',
            contextPath: '/IndexValues'
        },
        CustomPageDefinitions
    );
});