sap.ui.require(
    [
        'sap/fe/test/JourneyRunner',
        'com/sap/ntt4law/r2r/rates/indexvaluesrates/test/integration/FirstJourney',
		'com/sap/ntt4law/r2r/rates/indexvaluesrates/test/integration/pages/IndexValuesList',
		'com/sap/ntt4law/r2r/rates/indexvaluesrates/test/integration/pages/IndexValuesObjectPage'
    ],
    function(JourneyRunner, opaJourney, IndexValuesList, IndexValuesObjectPage) {
        'use strict';
        var JourneyRunner = new JourneyRunner({
            // start index.html in web folder
            launchUrl: sap.ui.require.toUrl('com/sap/ntt4law/r2r/rates/indexvaluesrates') + '/index.html'
        });

       
        JourneyRunner.run(
            {
                pages: { 
					onTheIndexValuesList: IndexValuesList,
					onTheIndexValuesObjectPage: IndexValuesObjectPage
                }
            },
            opaJourney.run
        );
    }
);