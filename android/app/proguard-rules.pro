# Keep source line numbers for debugging release stack traces
-keepattributes SourceFile,LineNumberTable
-keepattributes *Annotation*,Signature,InnerClasses,EnclosingMethod

# Keep WebView JavaScript interfaces intact (e.g. AndroidPrintBridge)
-keepattributes JavascriptInterface
-keepclassmembers class * {
    @android.webkit.JavascriptInterface <methods>;
}
-keepclassmembers class com.aistudio.documenteditor.abxzw2.MainActivity$AndroidPrintBridge {
    public *;
}

# Keep Capacitor bridge, plugins, and annotations
-keep class com.getcapacitor.** { *; }
-keep interface com.getcapacitor.** { *; }
-keep class com.capacitorjs.** { *; }
-keep class * extends com.getcapacitor.Plugin { *; }
-keepclassmembers class * extends com.getcapacitor.Plugin {
    @com.getcapacitor.PluginMethod public <methods>;
}

# Keep Cordova compatibility classes referenced by Capacitor plugins
-keep class org.apache.cordova.** { *; }
-dontwarn org.apache.cordova.**

# Keep AndroidX WebKit / Print / FileProvider classes
-keep class androidx.core.content.FileProvider { *; }
-keep class androidx.webkit.** { *; }
-dontwarn androidx.webkit.**

# Keep JSON classes used by native bridge
-keep class org.json.** { *; }

# Keep MainActivity and lifecycle callbacks
-keep public class com.aistudio.documenteditor.abxzw2.MainActivity { *; }

# Protect Office Parsers, PDF engine, SheetJS, LocalStorage, and Web Audio API
-keep class com.capacitorjs.plugins.app.** { *; }
-keep class com.capacitorjs.plugins.filesystem.** { *; }
-keep class com.capacitorjs.plugins.share.** { *; }
-keep class com.capacitorjs.plugins.keyboard.** { *; }
-keep class android.webkit.WebChromeClient$FileChooserParams { *; }
-keep class android.webkit.ValueCallback { *; }
-keepattributes *JavascriptInterface*, *EnclosingMethod*, *Signature*
-dontwarn android.webkit.**
-dontwarn java.lang.invoke.**
