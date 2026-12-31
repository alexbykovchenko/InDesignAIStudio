function trace(stage) {
 var f = File(cfg.tracePath); f.encoding = "UTF-8";
 if (f.open("a")) { f.writeln(new Date().toString()+" | "+stage); f.close(); }
}
var oldInteraction=app.scriptPreferences.userInteractionLevel;
try {
 app.scriptPreferences.userInteractionLevel=UserInteractionLevels.NEVER_INTERACT;
 trace("interaction disabled");
