sap.ui.define([
    "sap/ui/base/ManagedObject",
    "sap/base/i18n/ResourceBundle",
    "sap/m/Dialog",
    "sap/m/InputBase",
    "sap/m/MessageToast",
    "sap/m/Popover",
    "sap/ui/Device",
    "sap/ui/base/Event",
    "sap/ui/core/Control",
    "sap/ui/core/Fragment",
    "sap/ui/core/library",
    "sap/ui/core/message/Message",
    "sap/ui/core/mvc/View",
    "sap/ui/core/syncStyleClass",
    "sap/ui/model/json/JSONModel",
    "sap/ui/model/odata/v2/ODataModel",
    "sap/ui/model/resource/ResourceModel",
    "sap/ui/unified/FileUploader",
    "../libs/xlsx.full.min"
],
    function (ManagedObject, ResourceBundle, Dialog, InputBase, MessageToast, Popover, Device,
        Event, Control, Fragment, library, Message, View, syncStyleClass, JSONModel,
        ODataModel, ResourceModel, FileUploader) {
        "use strict";

        /**-------------------- Constants --------------------*/
        /** @property Nome do Dialog da instancia */
        const DIALOG_PATH = "com.sap.ntt4law.r2r.rates.indexrates2.view.fragments.Upload"

        /** @property Nome do Model da instancia */
        const MODEL_NAME = "upload"

        /**-------------------- Attributes --------------------*/
        var _oInstance = null /** @property instancia singleton */
        var _oFragmentStores /** @property Store de dialogs por view */
        var _sContentDensityClass /** @property Density class para dispositivos móveis */
        var _sDialogName /** @property Nome do Dialog usado */
        var _sModelName /** @property Nome do Model usado */

        /**-------------------- Private Methods --------------------*/
        function getMethods() {

            /**
             * 
             * @param {Control} oControl 
             * @param {Control} oParent 
             */
            function _attachControlToParent(oControl, oParent) {
                syncStyleClass(_sContentDensityClass, oParent, oControl);
                oParent.addDependent(oControl);
            }

            /**
             * _destroy - Método para destruir controls e objetos do store
             * @private
             */
            function _destroy() {
                const aProperties = Object.getOwnPropertyNames(_oFragmentStores);
                if (aProperties && aProperties.length) {
                    aProperties.forEach(sProperty => {
                        let oFragmentStore = _oFragmentStores[sProperty];
                        let oFragment = oFragmentStore[_sDialogName];
                        if (oFragment) {
                            oFragment.destroy();
                        }
                        delete _oFragmentStores[sProperty];
                    });

                }
            }

            /**
             * 
             * @param {View} oView 
             * @param {Dialog} oNewFragment 
             */
            function _fragmentLoadedfunction(oView, oNewFragment) {
                _attachControlToParent(oNewFragment, oView);
                const oModel = new JSONModel();
                oNewFragment.setModel(oModel, _sModelName);
                _initializeDialog(oModel, oNewFragment);
                _oFragmentStores[oView.getId()][_sDialogName] = oNewFragment;
                _makeBusyAware(oNewFragment);
            };

            /**
             * 
             * @param {View} oView 
             * @returns 
             */
            function _getControl(oView) {
                const sViewId = oView.getId();
                const oFragmentStore = _oFragmentStores[sViewId] || (_oFragmentStores[sViewId] = {});
                let oFragment = oFragmentStore[_sDialogName];
                if (oFragment) {
                    return oFragment;
                }

                const oController = _getDialogController(oView, this);
                // Fragment.load({ name: "com.sap.ntt4law.f2r.nlcol.zbillingrules.view.fragments.Upload" }).then(function(oFragmentNew) {
                //     console.log("entrou");
                //     _fragmentLoadedfunction(oView, oFragmentNew);
                //      });
                //         // _fragmentLoadedfunction(oView, oFragmentNew)};
                return (Fragment.load ?
                    Fragment.load({ id: sViewId, name: _sDialogName, controller: oController, type: "XML" })

                    : Promise.resolve(sap.ui.xmlfragment(sViewId, _sDialogName, oController)))
                    .then((oFragmentNew) => {
                        _fragmentLoadedfunction(oView, oFragmentNew);
                        return oFragmentNew;
                    });
            }

            /**
             * 
             * @param {View} oView 
             * @param {PopUpUploadZPL} oInstance 
             * @returns 
             */
            function _getDialogController(oView, oInstance) {
                var oFragment, //: Dialog,
                    oLocalModel; //: JSONModel;
                return {
                    onDialogUploadAfterOpen: function () {
                        oFragment = _oFragmentStores[oView.getId()][_sDialogName];
                        oLocalModel = oFragment.getModel(_sModelName);
                    },
                    onDialogUploadAfterClose: function () {
                        oLocalModel = oFragment = undefined;
                    },

                    /**
                     * 
                     * @param {Event} oEvent 
                     */
                    onButtonUploadPress: function (oEvent) {

                        var oFragment, //: Dialog,
                            oLocalModel; //: JSONModel;

                        oFragment = _oFragmentStores[oView.getId()][_sDialogName];
                        oLocalModel = oFragment.getModel(_sModelName);

                        const oFileUploader = oView.byId("idLabelFilenameFileUploader");

                        const oFileUpload = oFileUploader.oFileUpload;
                        if (!oFileUpload || !oFileUpload.files || oFileUpload.files.length === 0) {
                            MessageToast.show("Nenhum arquivo selecionado");
                            return;
                        }


                        // >>> FUNCIONANDO COM ARQUIVOS COM MENOS DE 15K
                        const oFile = oFileUpload.files[0];
                        const reader = new FileReader();

                        reader.onload = function (e) {

                            const data = new Uint8Array(e.target.result);

                            let excelBinary;
                            const len = data.byteLength;
                            for (let i = 0; i < len; i++) {
                                excelBinary += String.fromCharCode(data[i]);
                            }

                            const workbook = XLSX.read(data, { type: "array" });

                            const sheetName = workbook.SheetNames[0];
                            const sheet = workbook.Sheets[sheetName];

                            const jsonData = XLSX.utils.sheet_to_json(sheet, { header: 1 });

                            let oModel = oView.getModel();
                            let iCount = 0;

                            let oBindinglinst = oModel.bindList("/IndexValues"); 
                            
                            jsonData.forEach(function(oItem){
                                let bool_var;
                                if ( iCount > 0 && oItem.length > 0) {

                                    oBindinglinst.create({
                                        "IndexTp"       : oItem[0].toString(),
                                        "EffectiveDate" : oItem[1].toString(),
                                        "IndexValue"    : oItem[2].toString(),
                                        "IsActiveEntity": true
                                    })
                                }
                                iCount = iCount + 1;

                            });

                            let total = jsonData.length - 1;
                            
                            oModel.submitBatch("$auto");
                            MessageToast.show("Upload concluído. Foram inseridos " + total + " registros");


                        }.bind(this);

                        reader.readAsArrayBuffer(oFile);

                        //MessageToast.show("Arquivo selecionado: " + oFile.name);
                        //<<< FUNCIONANDO COM ARQUIVOS COM MENOS DE 15K


                        // oLocalModel.setProperty("/busy", true);
                        // oLocalModel.setProperty("/excelFilename", oFileUpload)
                        // const oModel = oView.getController().getOwnerComponent().getModel();
                        // const oI18NModel = oView.getController().getOwnerComponent().getModel("i18n");
                        // const sServiceUrl = oModel.sServiceUrl; //Necessário para pegar o path correto no workzone
                        // let sUrl = `${sServiceUrl}`;
                        // // let sUrl = `${sServiceUrl}/LabelContent(LabelID='${oLocalModel.getProperty("/labelId")}',Version=${oLocalModel.getProperty("/version")}m)/LabelData`;
                        // MessageToast.show("Iniciando Upload");
                        // oFileUploader.setUploadUrl(sUrl);
                        // _validateInput(oView, oLocalModel, oI18NModel.getResourceBundle())
                        //     //.then(function () {
                        //     //    return _validateInputoFileUploader.checkFileReadable();
                        //     //}).then(function () {
                        //     //.then(function (){
                        //     //    return oInstance._postLabel(oModel, oLocalModel);
                        //     //}).then(function () {
                        //     .then(function () {
                        //         oFileUploader.upload(true);
                        //     }).catch(function (oError) {
                        //         oLocalModel.setProperty("/busy", false);
                        //         try {
                        //             const oFault = JSON.parse(oError.responseText);
                        //             const sMsg = `Error: ${oFault.error?.code} - ${oFault.error?.message?.value || oFault.error?.message}`;
                        //             MessageToast.show(sMsg);
                        //         } catch (oErr) {
                        //             const sMsg = oError instanceof Object ? JSON.stringify(oError) : oError;
                        //             MessageToast.show(sMsg);
                        //         }
                        //     });

                    },
                    /**
                     * 
                     * @param {Event} oEvent 
                     */
                    onButtonUploadDialClosePress: function (oEvent) {
                        oFragment.close();
                    },
                    /**
                     * 
                     * @param {Event} oEvent 
                     */
                    onChange: function (oEvent) {
                        const oControl = oEvent.getSource();
                        oControl.setValueState(ValueState.None);
                        oControl.setValueStateText("");
                    },
                    /**
                     * 
                     * @param {Event} oEvent 
                     */
                    onValidationSuccess: function (oEvent) {
                        const oControl = oEvent.getSource();
                        oControl.setValueState(ValueState.None);
                        oControl.setValueStateText("");
                    },
                    /**
                     * 
                     * @param {Event} oEvent 
                     */
                    onValidationError: function (oEvent) {
                        const oControl = oEvent.getSource();
                        oControl.setValueState(ValueState.Error);
                        // @ts-ignore
                        oControl.setValueStateText(oEvent.getParameter("message"));
                    },
                    /**
                     * 
                     * @param {Event} oEvent 
                     */
                    onUploadComplete: function (oEvent) {
                        oLocalModel.setProperty("/busy", false);
                        let sMessage;
                        // @ts-ignore
                        const sResponse = oEvent.getParameter("responseRaw"),
                            iStatus = oEvent.getParameter("status"),
                            aRegexResult = /\d{4}/.exec(sResponse),
                            iHttpStatusCode = (aRegexResult && parseInt(aRegexResult[0]) || iStatus || 500),
                            oFileUploader = oView.byId("idExcelFilenameFileUploader");

                        if (iHttpStatusCode === 200 || iHttpStatusCode === 204) {
                            sMessage = sResponse + " (Upload Success)";
                            oFragment.close();
                            oFileUploader.clear();
                            const oMainController = oView.getController();
                            oMainController.extensionAPI.refreshTable();
                        } else {
                            sMessage = sResponse + " (Upload Error)";
                        }
                        MessageToast.show(sMessage);
                    }
                };
            }

            /**
             * private _initializeDialog - Inicialização do model do dialog
             * @private
             * @param {JSONModel} oModel Model do Dialog
             * @param {Dialog} oFragment Dialog de tela
            */
            function _initializeDialog(oModel, oFragment) {
                oModel.setProperty("/", {
                    "busy": false,
                    "busyDelay": 0,
                    "excelFilename": undefined
                });
            }

            /**
             * private _makeBusyAware - Método para abrir o popup dinamicamente
             * @private
             * @param {Control} oControl controle gerado
             */
            function _makeBusyAware(oControl) {
                let sOpenFunction;
                if (oControl instanceof Dialog) {
                    sOpenFunction = "open";
                } else if (oControl instanceof Popover) {
                    sOpenFunction = "openBy";
                }
                if (sOpenFunction) {
                    const fnOpenFunction = oControl[sOpenFunction];
                    oControl[sOpenFunction] = function () {
                        fnOpenFunction.apply(oControl, arguments);
                    };
                }
            }

            /**
             * Validar input do arquivo
             * @param {View} oView 
             * @param {JSONModel} oLocalModel 
             * @param {ResourceBundle} oResourceBundle 
             * @returns {Promise<any>}
             */
            function _validateInput(oView, oLocalModel, oResourceBundle) {
                return new Promise((fnResolve, fnReject) => {
                    if (!oLocalModel.getProperty("/excelFilename")) {
                        let sMsg = oResourceBundle.getText("message.fileObligatory");
                        let oControl = oView.byId("idLabelFilenameFileUploader");
                        oView.fireValidationError({
                            element: oControl,
                            property: "value",
                            message: sMsg
                        });
                        fnReject(sMsg);
                        return;
                    }


                    fnResolve(null);
                });
            }

            return {
                _destroy: _destroy,
                _getControl: _getControl
            }
        }



        /**-------------------- Public Methods --------------------*/
        /**
         * @class
         * @classdesc Popup para upload de arquivo ZPL
         * @extends ManagedObject
         * @namespace com.sap.ntt4law.r2r.rates.indexrates2.models
         */
        class PopUpUploadZPL extends ManagedObject {
            static _oUploadDialog = ManagedObject.extend("com.sap.ntt4law.r2r.rates.indexrates2.models.UploadDialog", {
                /**
                 * constructor - construtor privado (singleton)
                 * @param {string} [sFragment] Nome do Fragment
                 * @param {string} [sModelName] Nome do Model
                 * @param {ManagedObject.ManagedObjectSettings} [mSettings]
                 * @param {object} [oScope]
                 */
                constructor: function (sFragment, sModelName, mSettings, oScope) {
                    //super(mSettings, oScope)
                    $.extend(this, getMethods())
                    ManagedObject.prototype.constructor.apply(this, [mSettings, oScope])

                    _sDialogName = (sFragment || DIALOG_PATH);
                    _sModelName = (sModelName || MODEL_NAME);
                    _oFragmentStores = {};
                    _sContentDensityClass = (Device.support.touch ? "sapUiSizeCozy" : "sapUiSizeCompact");
                },

                /**
                 * Destruicao do componente no exit do app
                 * @param {boolean} [bSuppressInvalidate]
                                                                                * @override
                                                                                */
                destroy: function (bSuppressInvalidate) {
                    this._destroy();
                    ManagedObject.prototype.destroy.apply(this, bSuppressInvalidate);
                },

                getUploadDialog: async function (oView) {
                    return this._getControl(oView);
                },

                test: async function () { console.log('deu certo'); }
            })
        }

        /**
         * Criador de instancia singleton
         * @param {string} [sFragment] Nome do Fragment
                                                                            * @param {string} [sModelName] Nome do Model
                                                                            * @param {ManagedObject.ManagedObjectSettings} [mSettings]
                                                                            * @param {object} [oScope]
                                                                            */
        function createNewInstance(sFragment, sModelName, mSettings, oScope) {
            _oInstance = new PopUpUploadZPL._oUploadDialog(sFragment, sModelName, mSettings, oScope)
            return _oInstance
        }

        /**
         * getInstance - instanciar o singleton
         * @param {string} [sFragment] Nome do Fragment
                                                                            * @param {string} [sModelName] Nome do Model
                                                                            * @param {ManagedObject.ManagedObjectSettings} [mSettings]
                                                                            * @param {object} [oScope]
                                                                            */
        function getInstance(sFragment, sModelName, mSettings, oScope) {
            return (_oInstance || createNewInstance(sFragment, sModelName, mSettings, oScope))
        }

        return {
            getInstance: getInstance
        }
    }

);
