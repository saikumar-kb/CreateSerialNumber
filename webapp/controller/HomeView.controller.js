sap.ui.define([
    "sap/ui/core/mvc/Controller",
    "sap/ui/model/Filter",
    "sap/ui/model/FilterOperator"
], (Controller, Filter, FilterOperator) => {
    "use strict";

    return Controller.extend("excelupload.controller.HomeView", {
        onInit() {
            this.localModel = new sap.ui.model.json.JSONModel();
            this.getView().setModel(this.localModel, "localModel");
        },
        onPressGo: function () {
            let oView = this.getView();
            let Material = oView.byId("idMaterial").getValue(),
                Serial = oView.byId("idSerial").getValue(),
                Plant = oView.byId("idPlant").getValue(),
                StorageLoc = oView.byId("idStorageLoc").getValue(),
                StockType = oView.byId("idStockType").getValue(),
                Supplier = oView.byId("idSupplier").getValue();
            let aFilters = [];
            if (Material) {
                aFilters.push(new Filter("Material", FilterOperator.EQ, Material));
            }
            if (Serial) {
                aFilters.push(new Filter("Serial", FilterOperator.EQ, Serial));
            }
            if (Plant) {
                aFilters.push(new Filter("Plant", FilterOperator.EQ, Plant));
            }
            if (StorageLoc) {
                aFilters.push(new Filter("StorageLocation", FilterOperator.EQ, StorageLoc));
            }
            if (StockType) {
                aFilters.push(new Filter("StockType", FilterOperator.EQ, StockType));
            }
            if (Supplier) {
                aFilters.push(new Filter("Supplier", FilterOperator.EQ, Supplier));
            }
            oView.byId("IdTable").getBinding("items").filter(aFilters);
        },
        onUpload: function (e) {
            this._import(e.getParameter("files") && e.getParameter("files")[0]);
        },
        _import: function (file) {
            var that = this;
            var excelData = {};
            if (file && window.FileReader) {
                var reader = new FileReader();
                reader.onload = function (e) {
                    var data = e.target.result;
                    var workbook = XLSX.read(data, {
                        type: 'binary'
                    });
                    workbook.SheetNames.forEach(function (sheetName) {
                        // Here is your object for every sheet in workbook
                        excelData = XLSX.utils.sheet_to_row_object_array(workbook.Sheets[sheetName]);
                    });
                    that.localModel.setData([]);
                    var newArr = []
                    // Setting the data to the local model 
                    excelData.forEach((row) => {
                        const values = Object.values(row);
                        const obj = {
                            Material: values[0],
                            Plant: values[1],
                            Serial: values[2],
                            StorageLocation: values[3],
                            StockType: values[4],
                            Supplier: values[5]
                        };
                        newArr.push(obj);
                    });
                    that.localModel.setData({
                        items: newArr
                    });
                    that.localModel.refresh(true);
                };
                reader.onerror = function (ex) {
                    console.log(ex);
                };
                reader.readAsBinaryString(file);
            }
        },
        onPressCreate: function () {
            let oModel = this.getView().getModel();
            let localModel = this.getView().getModel("localModel");
            var that = this;
            var jsonData = localModel.getData().items;
            const sPath = "/MaterialSerialNumber";
            const oBindingContext = oModel.bindList(sPath, null, null, null, {
                $$updateGroupId: "myCreateGroup"
            });
            for (var i = 0; i < jsonData.length; i++) {
                var obj = {
                    "Material": jsonData[i].Material || "",
                    "Plant": jsonData[i].Plant || "",
                    "StorageLocation": jsonData[i].StorageLocation || "",
                    "Supplier": jsonData[i].Supplier || "",
                    "InventoryStockType": jsonData[i].StockType || "",
                    "SerialNumber": jsonData[i].Serial || "",
                    "EquipmentCategory": "X"
                }
                oBindingContext.create(obj);
            }
            oModel.submitBatch("myCreateGroup").then((response) => {
                sap.m.MessageToast.show("Created")
            }).catch((oError) => {
                sap.m.MessageToast.show("Error")
            });
        },
        onPressCancel: function () {
            let localModel = this.getView().getModel("localModel");
            localModel.setData({
                items: []
            });
            localModel.updateBindings(true)
        }
    });
});