
const VideoStudio = {
  async generate(prompt, imageFile = null) {
    if (!prompt && !imageFile) {
      throw new Error("Video uchun tavsif yoki rasm kerak.");
    }

    const data = new FormData();
    data.append("prompt", prompt);

    if (imageFile) {
      data.append("image", imageFile);
    }

    const response = await fetch(
      "https://muzaffar-al-3.onrender.com/video",
      {
        method: "POST",
        body: data
      }
    );

    if (!response.ok) {
      throw new Error("Video yaratish API hali ulanmagan.");
    }

    return await response.blob();
  }
};

window.VideoStudio = VideoStudio;
