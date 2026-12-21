# -*- coding: utf-8 -*-
"""
Lõi AI nhận diện mệnh giá tiền Việt Nam (chuyển từ DuAn_NhanDienTien_AI.ipynb).
- Nạp mô hình MobileNetV2 Transfer Learning (.keras) đã huấn luyện trên Google Colab.
- Tiền xử lý giống hệt notebook: BGR -> RGB -> resize 224x224 (INTER_AREA) -> float32 thang 0-255
  (bước chuẩn hóa đã nằm BÊN TRONG mô hình).
- Ngưỡng tin cậy 60%, Grad-CAM tầng 'out_relu', câu đọc tiếng Việt gTTS.
"""
from __future__ import annotations

import base64
import io
import os
import time
from pathlib import Path

import cv2
import numpy as np

os.environ.setdefault("TF_CPP_MIN_LOG_LEVEL", "2")
import tensorflow as tf  # noqa: E402

IMG_SIZE = (224, 224)
CONF_THRESHOLD = 70.0
OOD_GAP_THRESHOLD = 0.78
OOD_DENSE_THRESHOLD = 0.60
OOD_DENSE_MARGIN = 0.06
OOD_NM_MAX = 0.48
CLASSES = ["1000", "2000", "5000", "10000", "20000", "50000",
           "100000", "200000", "500000", "khong_phai_tien"]
NOT_MONEY = "khong_phai_tien"
CLASS_LABELS_VN = {
    "1000": "1.000 VNĐ (Một nghìn đồng)",
    "2000": "2.000 VNĐ (Hai nghìn đồng)",
    "5000": "5.000 VNĐ (Năm nghìn đồng)",
    "10000": "10.000 VNĐ (Mười nghìn đồng)",
    "20000": "20.000 VNĐ (Hai mươi nghìn đồng)",
    "50000": "50.000 VNĐ (Năm mươi nghìn đồng)",
    "100000": "100.000 VNĐ (Một trăm nghìn đồng)",
    "200000": "200.000 VNĐ (Hai trăm nghìn đồng)",
    "500000": "500.000 VNĐ (Năm trăm nghìn đồng)",
    NOT_MONEY: "Không phải tiền / Không thấy tờ tiền",
}
MODEL_FILENAMES = ["best_mobilenetv2_currency.keras", "mobilenetv2_currency.keras"]


def _candidate_model_paths() -> list[Path]:
    here = Path(__file__).resolve().parent
    env = os.environ.get("MODEL_PATH")
    paths: list[Path] = [Path(env)] if env else []
    for folder in [here.parent / "models", here / "models", here.parent, Path(r"D:\XLA_Kien")]:
        for name in MODEL_FILENAMES:
            paths.append(folder / name)
    return paths


def find_model_path() -> Path | None:
    for p in _candidate_model_paths():
        if p.is_file():
            return p
    return None


class CurrencyRecognizer:
    def __init__(self) -> None:
        self.model = None
        self.feat_model = None
        self.grad_model = None
        self.gap_prototypes: np.ndarray | None = None
        self.dense_prototypes: np.ndarray | None = None
        self.logit_bias: np.ndarray | None = None
        self.model_path: Path | None = None
        self.load_error: str | None = None
        self.gradcam_layer: str | None = None

    # ------------------------------------------------------------------ load
    def load(self) -> bool:
        path = find_model_path()
        if path is None:
            self.load_error = ("Chưa tìm thấy file mô hình 'best_mobilenetv2_currency.keras'. "
                               "Hãy chép file từ Google Drive vào thư mục models/.")
            return False
        try:
            self.model = tf.keras.models.load_model(str(path), compile=False)
            self.model_path = path
            self._build_grad_model()
            self._load_ood_prototypes(path.parent)
            # warm-up để lần dự đoán đầu tiên không bị chậm
            dummy = np.zeros((1, *IMG_SIZE, 3), dtype="float32")
            if self.feat_model is not None:
                self.feat_model(dummy, training=False)
            else:
                self.model(dummy, training=False)
            self.load_error = None
            return True
        except Exception as e:  # pragma: no cover
            self.load_error = f"Lỗi nạp mô hình: {e}"
            self.model = None
            return False

    def _load_ood_prototypes(self, model_dir: Path) -> None:
        """Nạp vector đặc trưng chuẩn đa tỷ lệ 2 tầng (gap_layer 1280-D + dense_2 256-D) & vector khử lệch logit."""
        self.feat_model = None
        self.gap_prototypes = None
        self.dense_prototypes = None
        self.logit_bias = None
        proto_path = model_dir / "money_prototypes.npz"
        if not proto_path.is_file():
            return
        try:
            gap = self.model.get_layer("gap_layer").output
            dense = self.model.get_layer("dense_2").output
            self.feat_model = tf.keras.models.Model(inputs=self.model.inputs, outputs=[gap, dense, self.model.output])
            data = np.load(str(proto_path))
            self.gap_prototypes = data["gap_prototypes"].astype("float32")
            self.dense_prototypes = data["dense_prototypes"].astype("float32")
            if "logit_bias" in data:
                self.logit_bias = data["logit_bias"].astype("float32")
        except Exception:
            self.feat_model = None
            self.gap_prototypes = None
            self.dense_prototypes = None
            self.logit_bias = None

    def _build_grad_model(self) -> None:
        layer_name = None
        try:
            self.model.get_layer("out_relu")
            layer_name = "out_relu"
        except ValueError:
            for layer in reversed(self.model.layers):
                if isinstance(layer, tf.keras.layers.Conv2D) or "conv" in layer.name:
                    try:
                        if len(layer.output.shape) == 4:
                            layer_name = layer.name
                            break
                    except Exception:
                        continue
        if layer_name:
            self.gradcam_layer = layer_name
            self.grad_model = tf.keras.models.Model(
                inputs=self.model.inputs,
                outputs=[self.model.get_layer(layer_name).output, self.model.output],
            )

    @property
    def ready(self) -> bool:
        return self.model is not None

    # -------------------------------------------------------------- gradcam
    def _gradcam(self, img_batch: np.ndarray, pred_index: int) -> np.ndarray | None:
        if self.grad_model is None:
            return None
        with tf.GradientTape() as tape:
            conv_out, preds = self.grad_model(img_batch, training=False)
            class_channel = preds[:, pred_index]
        grads = tape.gradient(class_channel, conv_out)
        pooled = tf.reduce_mean(grads, axis=(0, 1, 2))
        heatmap = conv_out[0] @ pooled[..., tf.newaxis]
        heatmap = tf.squeeze(heatmap)
        heatmap = tf.maximum(heatmap, 0) / (tf.math.reduce_max(heatmap) + 1e-8)
        return heatmap.numpy()

    @staticmethod
    def _overlay(img_rgb: np.ndarray, heatmap: np.ndarray, alpha: float = 0.42) -> np.ndarray:
        jet = cv2.applyColorMap(np.uint8(255 * heatmap), cv2.COLORMAP_JET)
        jet = cv2.cvtColor(jet, cv2.COLOR_BGR2RGB)
        jet = cv2.resize(jet, (img_rgb.shape[1], img_rgb.shape[0]))
        return cv2.addWeighted(img_rgb, 1 - alpha, jet, alpha, 0)

    @staticmethod
    def _to_b64_jpg(img_rgb: np.ndarray) -> str:
        ok, buf = cv2.imencode(".jpg", cv2.cvtColor(img_rgb, cv2.COLOR_RGB2BGR), [cv2.IMWRITE_JPEG_QUALITY, 90])
        return base64.b64encode(buf.tobytes()).decode("ascii") if ok else ""

    @staticmethod
    def _make_tta_batch(img_rgb: np.ndarray, is_roi: bool = False) -> tuple[np.ndarray, np.ndarray, np.ndarray]:
        """Tạo tập đa góc nhìn (ROI-Aware Multi-View TTA):
        - is_roi=True (khung quét iPhone/Webcam đã cắt sẵn): giữ trọn 4 góc con số mệnh giá, thêm dải loại bỏ ngón tay mép dưới.
        - is_roi=False (ảnh tải lên toàn cảnh): cắt trung tâm 72% & 60% để loại nhiễu nền bàn phím/mặt bàn + xoay 90° nếu ảnh dọc.
        """
        h, w = img_rgb.shape[:2]
        v_full = cv2.resize(img_rgb, IMG_SIZE, interpolation=cv2.INTER_AREA)

        if h >= 120 and w >= 120:
            if is_roi:
                v_t1 = cv2.resize(img_rgb[int(h * 0.05):int(h * 0.95), int(w * 0.03):int(w * 0.97)], IMG_SIZE, interpolation=cv2.INTER_AREA)
                v_t2 = cv2.resize(img_rgb[int(h * 0.06):int(h * 0.78), int(w * 0.04):int(w * 0.96)], IMG_SIZE, interpolation=cv2.INTER_AREA)
                views = [v_full, v_t1, v_t2, cv2.rotate(v_t1, cv2.ROTATE_180)]
                weights = np.array([0.30, 0.25, 0.30, 0.15], dtype="float32")
            else:
                mh1, mw1 = int(h * 0.14), int(w * 0.14)
                c72 = img_rgb[mh1:h - mh1, mw1:w - mw1]
                v_c72 = cv2.resize(c72, IMG_SIZE, interpolation=cv2.INTER_AREA)

                mh2, mw2 = int(h * 0.20), int(w * 0.20)
                c60 = img_rgb[mh2:h - mh2, mw2:w - mw2]
                v_c60 = cv2.resize(c60, IMG_SIZE, interpolation=cv2.INTER_AREA)

                views = [v_full, v_c72, v_c60, cv2.rotate(v_c72, cv2.ROTATE_180)]
                weights = np.array([0.20, 0.30, 0.25, 0.25], dtype="float32")
                if h > w * 1.15:
                    views.append(cv2.rotate(v_c72, cv2.ROTATE_90_CLOCKWISE))
                    weights = np.array([0.15, 0.25, 0.20, 0.20, 0.20], dtype="float32")
        else:
            views = [v_full, cv2.rotate(v_full, cv2.ROTATE_180)]
            weights = np.array([0.65, 0.35], dtype="float32")

        return np.stack(views, axis=0).astype("float32"), weights, v_full

    # -------------------------------------------------------------- predict
    def predict(self, image_bytes: bytes, with_gradcam: bool = True, with_audio: bool = False, is_roi: bool = False) -> dict:
        if not self.ready:
            raise RuntimeError(self.load_error or "Mô hình chưa sẵn sàng.")
        arr = np.frombuffer(image_bytes, dtype=np.uint8)
        img_bgr = cv2.imdecode(arr, cv2.IMREAD_COLOR)
        if img_bgr is None:
            raise ValueError("File tải lên không phải là ảnh hợp lệ (JPG/PNG/BMP/WEBP).")

        img_rgb = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2RGB)
        tta_batch, weights, img_resized = self._make_tta_batch(img_rgb, is_roi=is_roi)
        img_batch = np.expand_dims(img_resized.astype("float32"), axis=0)

        t0 = time.perf_counter()
        gap_sim = 1.0
        dense_sim = 1.0
        dense_nm = 0.0
        if self.feat_model is not None and self.gap_prototypes is not None and self.dense_prototypes is not None:
            gap_t, dense_t, probs_t = self.feat_model(tta_batch, training=False)
            probs_raw = (probs_t.numpy() * weights[:, None]).sum(axis=0)
            g = (gap_t.numpy() * weights[:, None]).sum(axis=0)
            g_norm = g / (np.linalg.norm(g) + 1e-8)
            d = (dense_t.numpy() * weights[:, None]).sum(axis=0)
            d_norm = d / (np.linalg.norm(d) + 1e-8)
            g_sims = g_norm @ self.gap_prototypes.T
            d_sims = d_norm @ self.dense_prototypes.T

            # Kết hợp Logit Softmax (đã khử thiên lệch lớp 20k) với độ tương đồng tâm cụm Prototype 2 tầng
            log_p = np.log(np.clip(probs_raw, 1e-7, 1.0))
            if self.logit_bias is not None and len(self.logit_bias) == len(CLASSES):
                log_p = log_p + self.logit_bias
            proto_logits = 10.0 * (0.65 * d_sims + 0.35 * g_sims)
            fused = 0.65 * log_p + 0.35 * proto_logits
            fused -= fused.max()
            probs = np.exp(fused)
            probs = (probs / probs.sum()).astype("float32")
        else:
            probs = (self.model(tta_batch, training=False).numpy() * weights[:, None]).sum(axis=0)
            g_sims = d_sims = None
        infer_ms = (time.perf_counter() - t0) * 1000

        pred_idx = int(np.argmax(probs))
        pred_class = CLASSES[pred_idx]
        confidence = float(probs[pred_idx]) * 100

        # Kiểm tra OOD 2 tầng (gap 1280-D + dense 256-D + biên độ so với lớp không phải tiền)
        is_ood = False
        if g_sims is not None and d_sims is not None and pred_idx < 9:
            gap_sim = float(g_sims[pred_idx])
            dense_sim = float(d_sims[pred_idx])
            dense_nm = float(d_sims[9])
            if (gap_sim < OOD_GAP_THRESHOLD
                    or dense_sim < OOD_DENSE_THRESHOLD
                    or dense_sim < dense_nm + OOD_DENSE_MARGIN
                    or dense_nm > OOD_NM_MAX):
                is_ood = True

        if is_ood or pred_class == NOT_MONEY:
            status = "khong_tien"
            pred_class = NOT_MONEY
            sentence = "Không phát hiện tờ tiền. Vui lòng đưa tờ tiền vào giữa khung hình."
            if is_ood:
                # Hiệu chỉnh phân bố xác suất theo Bộ lọc OOD 2 tầng để giao diện đồng bộ với kết quả cuối
                not_money_prob = float(np.clip(1.0 - max(0.0, dense_sim - 0.15), 0.78, 0.99))
                rem = 1.0 - not_money_prob
                other_sum = float(probs[:9].sum()) + 1e-8
                probs = np.array([float(probs[i]) / other_sum * rem for i in range(9)] + [not_money_prob], dtype="float32")
                pred_idx = 9
                confidence = not_money_prob * 100.0
        elif confidence < CONF_THRESHOLD:
            status = "khong_chac"
            sentence = "Không chắc chắn, vui lòng giữ yên và chụp lại."
        else:
            status = "ok"
            sentence = (f"Mệnh giá tờ tiền là {CLASS_LABELS_VN[pred_class]}. "
                        f"Độ tin cậy {confidence:.0f} phần trăm.")

        gradcam_b64 = ""
        if with_gradcam:
            heat = self._gradcam(img_batch, pred_idx)
            if heat is not None:
                gradcam_b64 = self._to_b64_jpg(self._overlay(img_resized, heat))

        audio_b64 = synthesize_speech_b64(sentence) if with_audio else ""

        top = sorted(range(len(CLASSES)), key=lambda i: float(probs[i]), reverse=True)
        return {
            "predicted_class": pred_class,
            "label": CLASS_LABELS_VN[pred_class],
            "value": int(pred_class) if pred_class.isdigit() and status == "ok" else 0,
            "confidence": round(confidence, 2),
            "ood_gap_sim": round(gap_sim, 3),
            "ood_dense_sim": round(dense_sim, 3),
            "status": status,
            "sentence": sentence,
            "inference_ms": round(infer_ms, 2),
            "probabilities": [{"class": CLASSES[i], "label": CLASS_LABELS_VN[CLASSES[i]],
                               "prob": round(float(probs[i]) * 100, 2)} for i in top],
            "gradcam_jpg_base64": gradcam_b64,
            "audio_mp3_base64": audio_b64,
        }


def synthesize_speech_b64(text: str) -> str:
    """Tạo giọng đọc tiếng Việt bằng gTTS (cần Internet). Lỗi mạng -> trả chuỗi rỗng, không làm hỏng kết quả."""
    try:
        from gtts import gTTS
        buf = io.BytesIO()
        gTTS(text=text, lang="vi").write_to_fp(buf)
        return base64.b64encode(buf.getvalue()).decode("ascii")
    except Exception:
        return ""

