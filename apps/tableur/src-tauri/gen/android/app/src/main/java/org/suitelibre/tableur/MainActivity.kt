package org.suitelibre.tableur

import android.content.Intent
import android.graphics.Color
import android.net.Uri
import android.os.Build
import android.os.Bundle
import android.os.CancellationSignal
import android.os.ParcelFileDescriptor
import android.print.PageRange
import android.print.PrintAttributes
import android.print.PrintDocumentAdapter
import android.print.PrintManager
import android.provider.OpenableColumns
import android.util.Base64
import android.view.View
import android.webkit.JavascriptInterface
import android.webkit.WebView
import androidx.activity.enableEdgeToEdge
import androidx.core.view.ViewCompat
import androidx.core.view.WindowCompat
import androidx.core.view.WindowInsetsCompat
import org.json.JSONObject

class MainActivity : TauriActivity() {
  private var webView: WebView? = null
  /** Document reçu par « Ouvrir avec » ou « Partager », en attente que la page le demande. */
  @Volatile private var pending: Uri? = null

  override fun onCreate(savedInstanceState: Bundle?) {
    enableEdgeToEdge()
    super.onCreate(savedInstanceState)
    // L'application ne passe pas sous la barre d'état, la barre de navigation ni le clavier :
    // on lui laisse la place, et ces bandes prennent la couleur de la bande des onglets.
    val content = findViewById<View>(android.R.id.content)
    content.setBackgroundColor(Color.parseColor("#0B7A5F"))
    WindowCompat.getInsetsController(window, content).isAppearanceLightStatusBars = false
    ViewCompat.setOnApplyWindowInsetsListener(content) { v, insets ->
      val bars = insets.getInsets(WindowInsetsCompat.Type.systemBars() or WindowInsetsCompat.Type.displayCutout())
      val ime = insets.getInsets(WindowInsetsCompat.Type.ime())
      v.setPadding(bars.left, bars.top, bars.right, maxOf(bars.bottom, ime.bottom))
      WindowInsetsCompat.CONSUMED
    }
    if (savedInstanceState == null) takeIntent(intent)
  }

  override fun onNewIntent(intent: Intent) {
    super.onNewIntent(intent)
    setIntent(intent)
    // L'application est déjà ouverte : on la prévient qu'un document attend.
    if (takeIntent(intent)) webView?.post { webView?.evaluateJavascript("window.__tableurIncoming && window.__tableurIncoming()", null) }
  }

  override fun onWebViewCreate(webView: WebView) {
    this.webView = webView
    webView.addJavascriptInterface(Bridge(), "TableurAndroid")
  }

  private fun takeIntent(intent: Intent?): Boolean {
    val uri: Uri? = when (intent?.action) {
      Intent.ACTION_VIEW -> intent.data
      Intent.ACTION_SEND ->
        if (Build.VERSION.SDK_INT >= 33) intent.getParcelableExtra(Intent.EXTRA_STREAM, Uri::class.java)
        else @Suppress("DEPRECATION") (intent.getParcelableExtra(Intent.EXTRA_STREAM) as? Uri)
      Intent.ACTION_SEND_MULTIPLE ->
        (if (Build.VERSION.SDK_INT >= 33) intent.getParcelableArrayListExtra(Intent.EXTRA_STREAM, Uri::class.java)
         else @Suppress("DEPRECATION") intent.getParcelableArrayListExtra<Uri>(Intent.EXTRA_STREAM))?.firstOrNull()
      else -> null
    }
    if (uri != null) pending = uri
    return uri != null
  }

  private fun displayName(uri: Uri): String {
    try {
      contentResolver.query(uri, arrayOf(OpenableColumns.DISPLAY_NAME), null, null, null)?.use { c ->
        if (c.moveToFirst()) c.getString(0)?.let { if (it.isNotBlank()) return it }
      }
    } catch (_: Exception) { }
    return uri.lastPathSegment?.substringAfterLast('/') ?: "Classeur"
  }

  /** Fonctions appelées depuis la page (window.TableurAndroid). Aucun accès réseau : fichiers locaux seulement. */
  inner class Bridge {
    /** Le document reçu, en JSON {name, mime, data(base64)}, ou une chaîne vide. */
    @JavascriptInterface
    fun takeFile(): String {
      val uri = pending ?: return ""
      pending = null
      return try {
        val bytes = contentResolver.openInputStream(uri)?.use { it.readBytes() } ?: return ""
        JSONObject()
          .put("name", displayName(uri))
          .put("mime", contentResolver.getType(uri) ?: "")
          .put("data", Base64.encodeToString(bytes, Base64.NO_WRAP))
          .toString()
      } catch (e: Exception) {
        JSONObject().put("error", e.message ?: "lecture impossible").toString()
      }
    }

    /** Fichier › Quitter Tableur : ferme l'application et la retire des applications récentes. */
    @JavascriptInterface
    fun quit() {
      runOnUiThread { finishAndRemoveTask() }
    }

    /** Lien cliqué par l'utilisateur : confié au navigateur ou à la messagerie de l'appareil. */
    @JavascriptInterface
    fun openUrl(url: String) {
      val uri = Uri.parse(url)
      if (uri.scheme?.lowercase() !in listOf("https", "http", "mailto", "tel")) return
      val action = when (uri.scheme?.lowercase()) { "mailto" -> Intent.ACTION_SENDTO; "tel" -> Intent.ACTION_DIAL; else -> Intent.ACTION_VIEW }
      runOnUiThread { try { startActivity(Intent(action, uri).addFlags(Intent.FLAG_ACTIVITY_NEW_TASK)) } catch (_: Exception) { } }
    }

    /** Impression (et « Enregistrer au format PDF ») par le service d'impression d'Android. */
    @JavascriptInterface
    fun print(title: String) {
      runOnUiThread {
        val wv = webView ?: return@runOnUiThread
        val pm = getSystemService(PRINT_SERVICE) as PrintManager
        val inner = wv.createPrintDocumentAdapter(title)
        val adapter = object : PrintDocumentAdapter() {
          override fun onStart() = inner.onStart()
          override fun onLayout(old: PrintAttributes?, new: PrintAttributes, cancel: CancellationSignal?, cb: LayoutResultCallback, extras: Bundle?) =
            inner.onLayout(old, new, cancel, cb, extras)
          override fun onWrite(pages: Array<out PageRange>, dest: ParcelFileDescriptor, cancel: CancellationSignal?, cb: WriteResultCallback) =
            inner.onWrite(pages, dest, cancel, cb)
          override fun onFinish() {
            inner.onFinish()
            wv.evaluateJavascript("window.__tableurPrintDone && window.__tableurPrintDone()", null)
          }
        }
        pm.print(title, adapter, PrintAttributes.Builder().setMediaSize(PrintAttributes.MediaSize.ISO_A4).build())
      }
    }
  }
}
