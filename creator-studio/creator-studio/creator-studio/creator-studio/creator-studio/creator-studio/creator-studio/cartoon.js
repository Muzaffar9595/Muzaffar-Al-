
const CartoonStudio = {
  async create(title, story, characterStyle) {
    if (!story.trim()) {
      throw new Error("Multfilm hikoyasini kiriting.");
    }

    const response = await fetch(
      "https://muzaffar-al-3.onrender.com/cartoon",
      {
        method: "POST",
        headers: {
          "Content-Type": "application/json"
        },
        body: JSON.stringify({
          title,
          story,
          character_style: characterStyle || "3D animation",
          language: "uz"
        })
      }
    );

    if (!response.ok) {
      throw new Error("Multfilm yaratish xizmati hali ulanmagan.");
    }

    return await response.json();
  }
};

window.CartoonStudio = CartoonStudio;
