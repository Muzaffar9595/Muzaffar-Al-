
const ImageStudio = {
  async generate(prompt, file) {
    if (!prompt && !file) {
      throw new Error("Rasm tavsifini yozing yoki rasm yuklang.");
    }

    const formData = new FormData();
    formData.append("prompt", prompt);

    if (file) {
      formData.append("image", file);
    }

    const response = await fetch(
      "https://muzaffar-al-3.onrender.com/image",
      {
        method: "POST",
        body: formData
      }
    );

    if (!response.ok) {
      throw new Error("Rasm yaratish xizmati hali ulanmagan.");
    }

    return await response.blob();
  }
};

window.ImageStudio = ImageStudio;
