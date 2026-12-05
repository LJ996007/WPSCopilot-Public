function OnLiteLoad() { return true; }
function OpenLitePanel() {
  var app=window.Application||window.wps;
  var id=app.PluginStorage.getItem('WPSCopilotPane');
  var pane;
  try { if(id)pane=app.GetTaskPane(id); } catch(e){}
  if(!pane){pane=app.CreateTaskPane(location.origin+'/panel.html');app.PluginStorage.setItem('WPSCopilotPane',pane.ID);}
  pane.Visible=true;
  try {pane.Width=380;} catch(e){}
  return true;
}
