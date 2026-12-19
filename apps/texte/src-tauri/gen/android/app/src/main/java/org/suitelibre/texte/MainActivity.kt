package org.suitelibre.texte

import android.graphics.Color
import android.os.Bundle
import android.view.View
import androidx.activity.enableEdgeToEdge
import androidx.core.view.ViewCompat
import androidx.core.view.WindowCompat
import androidx.core.view.WindowInsetsCompat

class MainActivity : TauriActivity() {
  override fun onCreate(savedInstanceState: Bundle?) {
    enableEdgeToEdge()
    super.onCreate(savedInstanceState)
    // L'application ne passe pas sous la barre d'état, la barre de navigation ni le clavier :
    // on lui laisse la place, et ces bandes prennent la couleur de la bande des onglets.
    val content = findViewById<View>(android.R.id.content)
    content.setBackgroundColor(Color.parseColor("#3046AB"))
    WindowCompat.getInsetsController(window, content).isAppearanceLightStatusBars = false
    ViewCompat.setOnApplyWindowInsetsListener(content) { v, insets ->
      val bars = insets.getInsets(WindowInsetsCompat.Type.systemBars() or WindowInsetsCompat.Type.displayCutout())
      val ime = insets.getInsets(WindowInsetsCompat.Type.ime())
      v.setPadding(bars.left, bars.top, bars.right, maxOf(bars.bottom, ime.bottom))
      WindowInsetsCompat.CONSUMED
    }
  }
}
