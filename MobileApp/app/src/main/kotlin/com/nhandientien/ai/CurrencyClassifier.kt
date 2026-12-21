package com.nhandientien.ai

import android.content.Context
import android.graphics.Bitmap
import android.os.SystemClock
import org.tensorflow.lite.Interpreter
import java.io.FileInputStream
import java.nio.ByteBuffer
import java.nio.ByteOrder
import java.nio.MappedByteBuffer
import java.nio.channels.FileChannel

enum class RecognitionStatus { OK, UNSURE, NOT_MONEY }

data class RecognitionResult(
    val predictedClass: String,
    val displayTitle: String,
    val spokenLabel: String,
    val sentence: String,
    val confidence: Float,
    val status: RecognitionStatus,
    val inferenceMs: Long,
    val vibrationHint: String
)

/**
 * Bộ phân loại tiền Việt Nam Offline bằng TensorFlow Lite (MobileNetV2 Transfer Learning).
 * Tiền xử lý khớp 100% lúc huấn luyện: RGB 224x224 float32 thang [0..255]
 * (lớp Rescaling(1/127.5, offset=-1.0) đã được nhúng sẵn trong file .tflite).
 */
class CurrencyClassifier(context: Context) : AutoCloseable {

    companion object {
        const val MODEL_FILE = "currency_mobilenetv2.tflite"
        const val INPUT_SIZE = 224
        const val CONF_THRESHOLD = 60.0f

        val CLASSES = arrayOf(
            "1000", "2000", "5000", "10000", "20000",
            "50000", "100000", "200000", "500000", "khong_phai_tien"
        )

        val DISPLAY_TITLES = mapOf(
            "1000" to "1.000 ₫",
            "2000" to "2.000 ₫",
            "5000" to "5.000 ₫",
            "10000" to "10.000 ₫",
            "20000" to "20.000 ₫",
            "50000" to "50.000 ₫",
            "100000" to "100.000 ₫",
            "200000" to "200.000 ₫",
            "500000" to "500.000 ₫",
            "khong_phai_tien" to "Không phải tiền"
        )

        val SPOKEN_LABELS = mapOf(
            "1000" to "một nghìn đồng",
            "2000" to "hai nghìn đồng",
            "5000" to "năm nghìn đồng",
            "10000" to "mười nghìn đồng",
            "20000" to "hai mươi nghìn đồng",
            "50000" to "năm mươi nghìn đồng",
            "100000" to "một trăm nghìn đồng",
            "200000" to "hai trăm nghìn đồng",
            "500000" to "năm trăm nghìn đồng",
            "khong_phai_tien" to "không phải tiền"
        )

        val VIBRATION_HINTS = mapOf(
            "1000" to "1 nhịp ngắn",
            "2000" to "2 nhịp ngắn",
            "5000" to "3 nhịp ngắn",
            "10000" to "1 nhịp dài",
            "20000" to "1 dài + 1 ngắn",
            "50000" to "1 dài + 2 ngắn",
            "100000" to "2 nhịp dài",
            "200000" to "2 dài + 1 ngắn",
            "500000" to "3 nhịp dài",
            "khong_phai_tien" to "Không rung"
        )
    }

    private val interpreter: Interpreter
    private val inputBuffer: ByteBuffer =
        ByteBuffer.allocateDirect(4 * INPUT_SIZE * INPUT_SIZE * 3).order(ByteOrder.nativeOrder())
    private val pixelBuffer = IntArray(INPUT_SIZE * INPUT_SIZE)

    init {
        val options = Interpreter.Options().apply {
            setNumThreads(4)
        }
        interpreter = Interpreter(loadModelFile(context), options)
    }

    private fun loadModelFile(context: Context): MappedByteBuffer {
        val afd = context.assets.openFd(MODEL_FILE)
        FileInputStream(afd.fileDescriptor).use { fis ->
            return fis.channel.map(FileChannel.MapMode.READ_ONLY, afd.startOffset, afd.declaredLength)
        }
    }

    @Synchronized
    fun classify(bitmap: Bitmap): RecognitionResult {
        val scaled = if (bitmap.width == INPUT_SIZE && bitmap.height == INPUT_SIZE) {
            bitmap
        } else {
            Bitmap.createScaledBitmap(bitmap, INPUT_SIZE, INPUT_SIZE, true)
        }

        scaled.getPixels(pixelBuffer, 0, INPUT_SIZE, 0, 0, INPUT_SIZE, INPUT_SIZE)
        inputBuffer.rewind()
        for (px in pixelBuffer) {
            // float32 trong [0..255] vì Rescaling đã nằm trong mô hình
            inputBuffer.putFloat(((px shr 16) and 0xFF).toFloat())
            inputBuffer.putFloat(((px shr 8) and 0xFF).toFloat())
            inputBuffer.putFloat((px and 0xFF).toFloat())
        }

        val output = Array(1) { FloatArray(CLASSES.size) }
        val t0 = SystemClock.elapsedRealtime()
        interpreter.run(inputBuffer, output)
        val inferMs = SystemClock.elapsedRealtime() - t0

        val probs = output[0]
        var bestIdx = 0
        var bestProb = probs[0]
        for (i in 1 until probs.size) {
            if (probs[i] > bestProb) {
                bestProb = probs[i]
                bestIdx = i
            }
        }

        val cls = CLASSES[bestIdx]
        val conf = bestProb * 100f
        val status: RecognitionStatus
        val sentence: String

        when {
            cls == "khong_phai_tien" && conf >= CONF_THRESHOLD -> {
                status = RecognitionStatus.NOT_MONEY
                sentence = "Không phát hiện tờ tiền. Vui lòng đưa tờ tiền vào giữa khung hình."
            }
            conf < CONF_THRESHOLD -> {
                status = RecognitionStatus.UNSURE
                sentence = "Không chắc chắn, vui lòng giữ yên và quét lại."
            }
            else -> {
                status = RecognitionStatus.OK
                val spoken = SPOKEN_LABELS[cls] ?: cls
                sentence = "Tờ $spoken. Độ tin cậy ${conf.toInt()} phần trăm."
            }
        }

        if (scaled !== bitmap) scaled.recycle()

        return RecognitionResult(
            predictedClass = cls,
            displayTitle = when (status) {
                RecognitionStatus.OK -> DISPLAY_TITLES[cls] ?: cls
                RecognitionStatus.UNSURE -> "Chưa chắc chắn"
                RecognitionStatus.NOT_MONEY -> "Không thấy tiền"
            },
            spokenLabel = SPOKEN_LABELS[cls] ?: cls,
            sentence = sentence,
            confidence = conf,
            status = status,
            inferenceMs = inferMs,
            vibrationHint = if (status == RecognitionStatus.OK) (VIBRATION_HINTS[cls] ?: "") else ""
        )
    }

    override fun close() {
        interpreter.close()
    }
}

