function toggleForm(){
  const content = document.getElementById("formContent");
  const icon = document.getElementById("toggleIcon");
  if(content.style.display === "none"){
    content.style.display = "flex";
    icon.innerHTML = "&#9650;"; // seta pra cima
  } else {
    content.style.display = "none";
    icon.innerHTML = "&#9660;"; // seta pra baixo
  }
}
