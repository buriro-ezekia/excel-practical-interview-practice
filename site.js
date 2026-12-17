"use strict";
const frame = document.getElementById("video-frame");
const playerCard = document.getElementById("watch");
const status = document.getElementById("video-status");
const chapters = [...document.querySelectorAll(".chapter-link")];
const reducedMotion = window.matchMedia("(prefers-reduced-motion: reduce)");
function loadVideo(seconds, title, time) {
  const start = Number(seconds);
  if (!Number.isInteger(start) || start < 0 || start > 1815) return;
  const iframe = document.createElement("iframe");
  iframe.src = "https://www.youtube-nocookie.com/embed/p7hN9XWL-uQ?autoplay=1&rel=0&start="+start;
  iframe.title = "Microsoft Excel Practical Interview Preparation — YouTube video";
  iframe.allow = "accelerometer; autoplay; clipboard-write; encrypted-media; gyroscope; picture-in-picture; web-share";
  iframe.referrerPolicy = "strict-origin-when-cross-origin";
  iframe.allowFullscreen = true;
  frame.replaceChildren(iframe);
  status.textContent = title ? time+" · "+title : "Full masterclass";
  for (const chapter of chapters) {
    if (title && Number(chapter.dataset.start) === start) chapter.setAttribute("aria-current","true");
    else chapter.removeAttribute("aria-current");
  }
  playerCard.scrollIntoView({behavior:reducedMotion.matches?"instant":"smooth",block:"start"});
  playerCard.focus({preventScroll:true});
}
document.getElementById("play-video").addEventListener("click",()=>loadVideo(0,"",""));
for (const chapter of chapters) {
  chapter.addEventListener("click", event=>{
    if (event.ctrlKey || event.metaKey || event.shiftKey || event.altKey || event.button !== 0) return;
    event.preventDefault();
    loadVideo(chapter.dataset.start,chapter.dataset.title,chapter.dataset.time);
  });
}
