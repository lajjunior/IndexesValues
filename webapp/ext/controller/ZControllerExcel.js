sap.ui.define([
    "../../models/UploadDialog",
    "sap/ui/core/mvc/ControllerExtension",
    "sap/ui/core/Fragment",
    "sap/m/MessageToast",
], function (UploadDialog, ControllerExtension, Fragment, MessageToast) {
    "use strict";

    return {
        ZOpenExcelDialog: function (oEvent) {

            sap.ui.require([
                "libs/xlsx.full.min"
            ]);

            var oModel = new sap.ui.model.json.JSONModel({
                itens: [] 
            });
           
            this._oUploadDialog = UploadDialog.getInstance("com.sap.ntt4law.r2r.rates.indexvaluesrates.view.fragments.Upload",  "UploadDialog");
            
            if (!this._oUploadDialog) {
                MessageToast.show('Erro ao carregar lib de dialog');
                return;
            }
             
            var oView = this.editFlow.getView();
            this.editFlow.getView().setModel(oModel, "ztanlrt_indexvl");
            
            this._oUploadDialog.getUploadDialog(oView)
                .then((oDialog) => {
                    oDialog.open()
                })
            .catch((oError) => {
                    if (oError.message)
                        MessageToast.show('Erro ao abrir janela de upload');
                });

        }
    };
});