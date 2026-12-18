
const FilmStudio = {
  async create(title, story, characters) {
    if (!story.trim()) {
      throw new Error("Film ssenariysini kiriting.");
    }

    const response = await fetch(
      "https://muzaffar-al-3.onrender.com/film",
      {
        method: "POST",
        headers: {
          "Content-Type": "application/json"
        },
        body: JSON.stringify({
          title,
          story,
          characters
        })
      }
    );

    if (!response.ok) {
      throw new Error("Film yaratish xizmati hali ulanmagan.");
    }

    return await response.json();
  }
};

window.FilmStudio = FilmStudio;
