sap.ui.define(['sap/fe/test/ObjectPage'], function(ObjectPage) {
    'use strict';

    var CustomPageDefinitions = {
        actions: {},
        assertions: {}
    };

    return new ObjectPage(
        {
            appId: 'com.sap.ntt4law.r2r.rates.indexvaluesrates',
            componentId: 'IndexValuesObjectPage',
            contextPath: '/IndexValues'
        },
        CustomPageDefinitions
    );
});