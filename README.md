
("question").value = event.results[0][0].transcript;
  };
  recognition.onerror = function() {
    alert("Ovoz aniqlanmadi. Qayta urinib ko‘ring.");
  };
  recognition.start();
}

function readAnswer() {
  const messages = document.querySelectorAll(".ai");
  if (!messages.length) return;

  const last = messages[messages.length - 1].textContent;
  const speech = new SpeechSynthesisUtterance(last);
  speech.lang = "uz-UZ";
  speechSynthesis.speak(speech);
}

function clearChat() {
  chat.innerHTML = "";
  addMessage("Assalomu alaykum! Men MUZAFFAR AI. Sizga qanday yordam beray?", "ai");
}

document.getElementById("question").addEventListener("keydown", function(event) {
  if (event.key === "Enter") sendMessage();
});
</script>
</body>
</html>
