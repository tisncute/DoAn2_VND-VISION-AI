package com.nhandientien.ai

import android.content.Context
import android.os.Build
import android.os.VibrationEffect
import android.os.Vibrator
import android.os.VibratorManager
import android.speech.tts.TextToSpeech
import java.util.Locale

class FeedbackHelper(context: Context) {

    private var ttsReady = false
    private val tts: TextToSpeech = TextToSpeech(context.applicationContext) { status ->
        if (status == TextToSpeech.SUCCESS) {
            val res = tts.setLanguage(Locale("vi", "VN"))
            ttsReady = res != TextToSpeech.LANG_MISSING_DATA && res != TextToSpeech.LANG_NOT_SUPPORTED
            tts.setSpeechRate(1.0f)
        }
    }

    private val vibrator: Vibrator? = if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.S) {
        (context.getSystemService(Context.VIBRATOR_MANAGER_SERVICE) as? VibratorManager)?.defaultVibrator
    } else {
        @Suppress("DEPRECATION")
        context.getSystemService(Context.VIBRATOR_SERVICE) as? Vibrator
    }

    fun speak(text: String) {
        if (ttsReady) {
            tts.speak(text, TextToSpeech.QUEUE_FLUSH, null, "vnd_${System.currentTimeMillis()}")
        }
    }

    fun vibrateForDenomination(code: String) {
        val vib = vibrator ?: return
        if (!vib.hasVibrator()) return
        val s = 110L
        val l = 340L
        val gap = 120L

        val pattern: LongArray = when (code) {
            "1000" -> longArrayOf(0, s)
            "2000" -> longArrayOf(0, s, gap, s)
            "5000" -> longArrayOf(0, s, gap, s, gap, s)
            "10000" -> longArrayOf(0, l)
            "20000" -> longArrayOf(0, l, gap, s)
            "50000" -> longArrayOf(0, l, gap, s, gap, s)
            "100000" -> longArrayOf(0, l, gap, l)
            "200000" -> longArrayOf(0, l, gap, l, gap, s)
            "500000" -> longArrayOf(0, l, gap, l, gap, l)
            "unsure" -> longArrayOf(0, 60)
            else -> return
        }
        vib.vibrate(VibrationEffect.createWaveform(pattern, -1))
    }

    fun release() {
        tts.stop()
        tts.shutdown()
    }
}

