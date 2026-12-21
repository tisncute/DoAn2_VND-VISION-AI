package com.nhandientien.ai

import android.Manifest
import android.content.pm.PackageManager
import android.graphics.Bitmap
import android.graphics.ImageDecoder
import android.graphics.Matrix
import android.net.Uri
import android.os.Build
import android.os.Bundle
import android.os.SystemClock
import android.provider.MediaStore
import androidx.activity.ComponentActivity
import androidx.activity.compose.rememberLauncherForActivityResult
import androidx.activity.compose.setContent
import androidx.activity.result.contract.ActivityResultContracts
import androidx.camera.core.Camera
import androidx.camera.core.CameraSelector
import androidx.camera.core.ImageAnalysis
import androidx.camera.core.Preview
import androidx.camera.lifecycle.ProcessCameraProvider
import androidx.camera.view.PreviewView
import androidx.compose.foundation.BorderStroke
import androidx.compose.foundation.background
import androidx.compose.foundation.border
import androidx.compose.foundation.clickable
import androidx.compose.foundation.layout.*
import androidx.compose.foundation.rememberScrollState
import androidx.compose.foundation.shape.RoundedCornerShape
import androidx.compose.foundation.verticalScroll
import androidx.compose.material.icons.Icons
import androidx.compose.material.icons.filled.*
import androidx.compose.material3.*
import androidx.compose.runtime.*
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.draw.clip
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.vector.ImageVector
import androidx.compose.ui.platform.LocalContext
import androidx.compose.ui.semantics.contentDescription
import androidx.compose.ui.semantics.semantics
import androidx.compose.ui.text.font.FontWeight
import androidx.compose.ui.text.style.TextAlign
import androidx.compose.ui.unit.dp
import androidx.compose.ui.unit.sp
import androidx.compose.ui.viewinterop.AndroidView
import androidx.core.content.ContextCompat
import androidx.lifecycle.compose.LocalLifecycleOwner
import java.util.concurrent.Executors
import java.util.concurrent.atomic.AtomicBoolean

class MainActivity : ComponentActivity() {

    private lateinit var classifier: CurrencyClassifier
    private lateinit var feedback: FeedbackHelper

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        classifier = CurrencyClassifier(this)
        feedback = FeedbackHelper(this)

        setContent {
            MaterialTheme(colorScheme = darkColorScheme()) {
                CurrencyAppScreen(classifier = classifier, feedback = feedback)
            }
        }
    }

    override fun onDestroy() {
        super.onDestroy()
        feedback.release()
        classifier.close()
    }
}

@Composable
fun CurrencyAppScreen(classifier: CurrencyClassifier, feedback: FeedbackHelper) {
    val context = LocalContext.current
    val lifecycleOwner = LocalLifecycleOwner.current

    var hasCameraPermission by remember {
        mutableStateOf(
            ContextCompat.checkSelfPermission(context, Manifest.permission.CAMERA) == PackageManager.PERMISSION_GRANTED
        )
    }
    val permissionLauncher = rememberLauncherForActivityResult(
        ActivityResultContracts.RequestPermission()
    ) { granted -> hasCameraPermission = granted }

    LaunchedEffect(Unit) {
        if (!hasCameraPermission) {
            permissionLauncher.launch(Manifest.permission.CAMERA)
        }
    }

    var autoScan by remember { mutableStateOf(true) }
    var voiceEnabled by remember { mutableStateOf(true) }
    var vibrateEnabled by remember { mutableStateOf(true) }
    var torchOn by remember { mutableStateOf(false) }
    var showGuide by remember { mutableStateOf(false) }
    var result by remember { mutableStateOf<RecognitionResult?>(null) }
    var statusText by remember { mutableStateOf("Chạm vào màn hình hoặc đưa tờ tiền trước Camera") }
    var boundCamera by remember { mutableStateOf<Camera?>(null) }

    val analysisExecutor = remember { Executors.newSingleThreadExecutor() }
    val manualTrigger = remember { AtomicBoolean(false) }

    // Bộ lọc ổn định cho chế độ quét tự động
    val autoScanRef = rememberUpdatedState(autoScan)
    val voiceRef = rememberUpdatedState(voiceEnabled)
    val vibrateRef = rememberUpdatedState(vibrateEnabled)

    var lastAutoClass by remember { mutableStateOf<String?>(null) }
    var stableHits by remember { mutableIntStateOf(0) }
    var lastAutoAnalyzeAt by remember { mutableLongStateOf(0L) }
    var lastSpokenAt by remember { mutableLongStateOf(0L) }

    fun deliverFeedback(res: RecognitionResult, isManual: Boolean) {
        if (voiceRef.value) feedback.speak(res.sentence)
        if (vibrateRef.value) {
            when (res.status) {
                RecognitionStatus.OK -> feedback.vibrateForDenomination(res.predictedClass)
                RecognitionStatus.UNSURE -> if (isManual) feedback.vibrateForDenomination("unsure")
                RecognitionStatus.NOT_MONEY -> Unit
            }
        }
    }

    // Chọn ảnh từ thư viện điện thoại
    val galleryLauncher = rememberLauncherForActivityResult(ActivityResultContracts.GetContent()) { uri: Uri? ->
        if (uri == null) return@rememberLauncherForActivityResult
        statusText = "Đang phân tích ảnh từ thư viện..."
        analysisExecutor.execute {
            try {
                val bmp = if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.P) {
                    val src = ImageDecoder.createSource(context.contentResolver, uri)
                    ImageDecoder.decodeBitmap(src) { d, _, _ -> d.isMutableRequired = false; d.allocator = ImageDecoder.ALLOCATOR_SOFTWARE }
                } else {
                    @Suppress("DEPRECATION")
                    MediaStore.Images.Media.getBitmap(context.contentResolver, uri)
                }
                val res = classifier.classify(bmp)
                ContextCompat.getMainExecutor(context).execute {
                    result = res
                    statusText = "Ảnh từ thư viện (${res.inferenceMs} ms)"
                    deliverFeedback(res, isManual = true)
                }
            } catch (e: Exception) {
                ContextCompat.getMainExecutor(context).execute {
                    statusText = "Không đọc được ảnh: ${e.message}"
                }
            }
        }
    }

    DisposableEffect(Unit) {
        onDispose { analysisExecutor.shutdown() }
    }

    val bannerBg = when (result?.status) {
        RecognitionStatus.OK -> Color(0xFF065F46)
        RecognitionStatus.UNSURE -> Color(0xFF92400E)
        RecognitionStatus.NOT_MONEY -> Color(0xFF334155)
        null -> Color(0xFF1E293B)
    }

    Scaffold(containerColor = Color(0xFF0B1120)) { padding ->
        Column(
            modifier = Modifier
                .fillMaxSize()
                .padding(padding)
        ) {
            // 1. Vùng kết quả cực lớn, độ tương phản cao (chạm vào để đọc lại)
            Surface(
                color = bannerBg,
                modifier = Modifier
                    .fillMaxWidth()
                    .clickable {
                        result?.let { deliverFeedback(it, isManual = true) }
                            ?: feedback.speak("Đưa tờ tiền trước camera hoặc chạm màn hình để quét.")
                    }
                    .semantics { contentDescription = result?.sentence ?: "Kết quả nhận diện tiền" }
            ) {
                Column(
                    modifier = Modifier.padding(horizontal = 16.dp, vertical = 14.dp),
                    horizontalAlignment = Alignment.CenterHorizontally
                ) {
                    Text(
                        text = result?.displayTitle ?: "NHẬN DIỆN TIỀN AI",
                        fontSize = 36.sp,
                        fontWeight = FontWeight.ExtraBold,
                        color = Color.White,
                        textAlign = TextAlign.Center
                    )
                    Spacer(Modifier.height(4.dp))
                    val sub = result?.let {
                        val vibInfo = if (it.vibrationHint.isNotEmpty()) " • Rung: ${it.vibrationHint}" else ""
                        "${String.format("%.1f", it.confidence)}% • ${it.inferenceMs} ms$vibInfo"
                    } ?: "Chạy AI Offline 100% (TensorFlow Lite)"
                    Text(
                        text = sub,
                        fontSize = 15.sp,
                        color = Color(0xFFE2E8F0),
                        textAlign = TextAlign.Center
                    )
                }
            }

            // 2. Vùng Camera toàn màn hình — CHẠM BẤT KỲ ĐÂU ĐỂ QUÉT NGAY
            Box(
                modifier = Modifier
                    .weight(1f)
                    .fillMaxWidth()
                    .background(Color.Black)
                    .clickable {
                        if (hasCameraPermission) {
                            manualTrigger.set(true)
                            statusText = "Đang quét ngay..."
                        } else {
                            permissionLauncher.launch(Manifest.permission.CAMERA)
                        }
                    }
                    .semantics { contentDescription = "Chạm toàn màn hình để quét tờ tiền ngay lập tức" },
                contentAlignment = Alignment.Center
            ) {
                if (hasCameraPermission) {
                    AndroidView(
                        modifier = Modifier.fillMaxSize(),
                        factory = { ctx ->
                            val previewView = PreviewView(ctx).apply {
                                scaleType = PreviewView.ScaleType.FILL_CENTER
                            }
                            val cameraProviderFuture = ProcessCameraProvider.getInstance(ctx)
                            cameraProviderFuture.addListener({
                                val provider = cameraProviderFuture.get()
                                val preview = Preview.Builder().build().also {
                                    it.surfaceProvider = previewView.surfaceProvider
                                }
                                val analysis = ImageAnalysis.Builder()
                                    .setBackpressureStrategy(ImageAnalysis.STRATEGY_KEEP_ONLY_LATEST)
                                    .build()

                                analysis.setAnalyzer(analysisExecutor) { imageProxy ->
                                    try {
                                        val isManual = manualTrigger.getAndSet(false)
                                        val now = SystemClock.elapsedRealtime()
                                        if (!isManual && (!autoScanRef.value || now - lastAutoAnalyzeAt < 850L)) {
                                            return@setAnalyzer
                                        }
                                        lastAutoAnalyzeAt = now

                                        val raw = imageProxy.toBitmap()
                                        val rot = imageProxy.imageInfo.rotationDegrees
                                        val bmp = if (rot != 0) {
                                            val m = Matrix().apply { postRotate(rot.toFloat()) }
                                            Bitmap.createBitmap(raw, 0, 0, raw.width, raw.height, m, true).also { raw.recycle() }
                                        } else raw

                                        val res = classifier.classify(bmp)
                                        bmp.recycle()

                                        ContextCompat.getMainExecutor(ctx).execute {
                                            result = res
                                            statusText = if (isManual) "Đã quét thủ công (${res.inferenceMs} ms)"
                                            else "Quét tự động • Chạm màn hình để quét ngay"

                                            if (isManual) {
                                                deliverFeedback(res, isManual = true)
                                            } else {
                                                if (res.status == RecognitionStatus.OK && res.predictedClass == lastAutoClass) {
                                                    stableHits++
                                                } else {
                                                    lastAutoClass = res.predictedClass
                                                    stableHits = 1
                                                }
                                                val tNow = SystemClock.elapsedRealtime()
                                                if (res.status == RecognitionStatus.OK && stableHits == 2 && tNow - lastSpokenAt > 3500L) {
                                                    lastSpokenAt = tNow
                                                    deliverFeedback(res, isManual = false)
                                                }
                                            }
                                        }
                                    } finally {
                                        imageProxy.close()
                                    }
                                }

                                provider.unbindAll()
                                val cam = provider.bindToLifecycle(
                                    lifecycleOwner, CameraSelector.DEFAULT_BACK_CAMERA, preview, analysis
                                )
                                boundCamera = cam
                            }, ContextCompat.getMainExecutor(ctx))
                            previewView
                        }
                    )

                    // Khung canh tờ tiền nổi bật
                    Box(
                        modifier = Modifier
                            .fillMaxWidth(0.84f)
                            .aspectRatio(1.6f)
                            .border(3.dp, Color(0xFF38BDF8), RoundedCornerShape(18.dp))
                    )

                    // Dải gợi ý lớn ở cuối khung camera
                    Box(
                        modifier = Modifier
                            .align(Alignment.BottomCenter)
                            .padding(12.dp)
                            .clip(RoundedCornerShape(50))
                            .background(Color.Black.copy(alpha = 0.68f))
                            .padding(horizontal = 16.dp, vertical = 8.dp)
                    ) {
                        Text(
                            text = statusText,
                            color = Color.White,
                            fontSize = 14.sp,
                            fontWeight = FontWeight.Medium,
                            textAlign = TextAlign.Center
                        )
                    }
                } else {
                    Column(horizontalAlignment = Alignment.CenterHorizontally, modifier = Modifier.padding(24.dp)) {
                        Icon(Icons.Default.CameraAlt, contentDescription = null, tint = Color(0xFF38BDF8), modifier = Modifier.size(64.dp))
                        Spacer(Modifier.height(12.dp))
                        Text("Ứng dụng cần quyền Camera để quét tờ tiền", color = Color.White, fontSize = 18.sp, textAlign = TextAlign.Center)
                        Spacer(Modifier.height(16.dp))
                        Button(onClick = { permissionLauncher.launch(Manifest.permission.CAMERA) }) {
                            Text("Cấp quyền Camera", fontSize = 16.sp)
                        }
                    }
                }
            }

            // 3. Thanh điều khiển nút lớn dễ bấm
            Surface(color = Color(0xFF0F172A), tonalElevation = 6.dp) {
                Column(modifier = Modifier.fillMaxWidth().padding(10.dp), verticalArrangement = Arrangement.spacedBy(8.dp)) {
                    Row(modifier = Modifier.fillMaxWidth(), horizontalArrangement = Arrangement.spacedBy(8.dp)) {
                        ToggleTile(
                            label = if (autoScan) "Tự quét: BẬT" else "Tự quét: TẮT",
                            icon = Icons.Default.CenterFocusStrong,
                            active = autoScan,
                            modifier = Modifier.weight(1f)
                        ) { autoScan = !autoScan }

                        ToggleTile(
                            label = if (voiceEnabled) "Giọng: BẬT" else "Giọng: TẮT",
                            icon = Icons.Default.VolumeUp,
                            active = voiceEnabled,
                            modifier = Modifier.weight(1f)
                        ) { voiceEnabled = !voiceEnabled }

                        ToggleTile(
                            label = if (vibrateEnabled) "Rung: BẬT" else "Rung: TẮT",
                            icon = Icons.Default.Vibration,
                            active = vibrateEnabled,
                            modifier = Modifier.weight(1f)
                        ) { vibrateEnabled = !vibrateEnabled }
                    }

                    Row(modifier = Modifier.fillMaxWidth(), horizontalArrangement = Arrangement.spacedBy(8.dp)) {
                        ActionTile(
                            label = "Chọn ảnh",
                            icon = Icons.Default.PhotoLibrary,
                            color = Color(0xFF1D4ED8),
                            modifier = Modifier.weight(1f)
                        ) { galleryLauncher.launch("image/*") }

                        ActionTile(
                            label = if (torchOn) "Tắt Flash" else "Đèn Flash",
                            icon = if (torchOn) Icons.Default.FlashOn else Icons.Default.FlashOff,
                            color = if (torchOn) Color(0xFFD97706) else Color(0xFF334155),
                            modifier = Modifier.weight(1f)
                        ) {
                            torchOn = !torchOn
                            boundCamera?.cameraControl?.enableTorch(torchOn)
                        }

                        ActionTile(
                            label = "Mã rung",
                            icon = Icons.Default.HelpOutline,
                            color = Color(0xFF0F766E),
                            modifier = Modifier.weight(1f)
                        ) { showGuide = true }
                    }
                }
            }
        }
    }

    if (showGuide) {
        AlertDialog(
            onDismissRequest = { showGuide = false },
            title = { Text("Bảng mã rung theo mệnh giá", fontWeight = FontWeight.Bold) },
            text = {
                Column(modifier = Modifier.verticalScroll(rememberScrollState()), verticalArrangement = Arrangement.spacedBy(6.dp)) {
                    Text("Chạm vào từng mệnh giá để thử rung & nghe đọc:", fontSize = 13.sp, color = Color(0xFF94A3B8))
                    CurrencyClassifier.CLASSES.filter { it != "khong_phai_tien" }.forEach { code ->
                        Surface(
                            color = Color(0xFF1E293B),
                            shape = RoundedCornerShape(10.dp),
                            modifier = Modifier.fillMaxWidth().clickable {
                                feedback.vibrateForDenomination(code)
                                feedback.speak("Tờ ${CurrencyClassifier.SPOKEN_LABELS[code]}")
                            }
                        ) {
                            Row(
                                modifier = Modifier.padding(horizontal = 12.dp, vertical = 10.dp),
                                horizontalArrangement = Arrangement.SpaceBetween
                            ) {
                                Text(CurrencyClassifier.DISPLAY_TITLES[code] ?: code, fontWeight = FontWeight.Bold, color = Color.White)
                                Text(CurrencyClassifier.VIBRATION_HINTS[code] ?: "", color = Color(0xFF38BDF8))
                            }
                        }
                    }
                }
            },
            confirmButton = {
                Button(onClick = { showGuide = false }) { Text("Đóng") }
            }
        )
    }
}

@Composable
private fun ToggleTile(label: String, icon: ImageVector, active: Boolean, modifier: Modifier, onClick: () -> Unit) {
    Surface(
        onClick = onClick,
        shape = RoundedCornerShape(12.dp),
        color = if (active) Color(0xFF065F46) else Color(0xFF1E293B),
        border = BorderStroke(1.dp, if (active) Color(0xFF34D399) else Color(0xFF475569)),
        modifier = modifier.height(54.dp)
    ) {
        Row(
            modifier = Modifier.padding(horizontal = 6.dp),
            verticalAlignment = Alignment.CenterVertically,
            horizontalArrangement = Arrangement.Center
        ) {
            Icon(icon, contentDescription = null, tint = Color.White, modifier = Modifier.size(18.dp))
            Spacer(Modifier.width(4.dp))
            Text(label, color = Color.White, fontSize = 12.sp, fontWeight = FontWeight.SemiBold, maxLines = 1)
        }
    }
}

@Composable
private fun ActionTile(label: String, icon: ImageVector, color: Color, modifier: Modifier, onClick: () -> Unit) {
    Button(
        onClick = onClick,
        colors = ButtonDefaults.buttonColors(containerColor = color),
        shape = RoundedCornerShape(12.dp),
        contentPadding = PaddingValues(horizontal = 8.dp, vertical = 10.dp),
        modifier = modifier.height(54.dp)
    ) {
        Icon(icon, contentDescription = null, modifier = Modifier.size(20.dp))
        Spacer(Modifier.width(6.dp))
        Text(label, fontSize = 14.sp, fontWeight = FontWeight.Bold, maxLines = 1)
    }
}
