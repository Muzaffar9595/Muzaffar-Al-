
const API_BASE = "https://muzaffar-al-3.onrender.com";

async function create(type) {
  const prompt = document.getElementById("prompt").value.trim();
  const file = document.getElementById("upload").files[0];
  const status = document.getElementById("status");
  const result = document.getElementById("result");

  if (!prompt && !file) {
    status.textContent = "Iltimos, tavsif yozing yoki rasm yuklang.";
    return;
  }

  status.textContent = "⏳ So‘rovingiz tayyorlanmoqda...";
  result.innerHTML = "";

  try {
    if (type === "image") {
      status.textContent =
        "Rasm yaratish xizmati backendga ulanishi kerak. Hozircha rasm generatsiyasi sozlanmagan.";
      return;
    }

    if (type === "video" || type === "film" || type === "cartoon") {
      status.textContent =
        "Bu ijodiy xizmat uchun video generatsiya API ulanishi hali sozlanmagan.";
      return;
    }

  } catch (error) {
    status.textContent = "Xatolik: " + error.message;
  }
}
