sap.ui.define(["sap/ui/core/routing/HashChanger"], function (HashChanger) {
  "use strict";
  return {
    onNavigateToAnalytics: function (oEvent) {
      // Navigate to the analytics custom page via app router
      var oHashChanger = HashChanger.getInstance();
      oHashChanger.setHash("analytics");
    }
  };
});
