const form = document.getElementById("qr-form");
const urlInput = document.getElementById("url");
const errorMessage = document.getElementById("error");
const result = document.getElementById("result");
const qrOutput = document.getElementById("qrcode");
const shownUrl = document.getElementById("shown-url");
const downloadButton = document.getElementById("download");
const copyButton = document.getElementById("copy");

let currentUrl = "";

function getValidUrl(value) {
  let candidate = value.trim();

  if (!candidate) {
    throw new Error("Enter a website URL.");
  }

  if (!/^https?:\/\//i.test(candidate)) {
    candidate = "https://" + candidate;
  }

  let parsedUrl;
  try {
    parsedUrl = new URL(candidate);
  } catch {
    throw new Error("Enter a valid URL, such as https://example.com.");
  }

  if (!["http:", "https:"].includes(parsedUrl.protocol) ||
      !parsedUrl.hostname.includes(".")) {
    throw new Error("Enter a valid website address, such as https://example.com.");
  }

  return parsedUrl.href;
}

form.addEventListener("submit", (event) => {
  event.preventDefault();
  errorMessage.textContent = "";

  try {
    currentUrl = getValidUrl(urlInput.value);

    if (typeof QRCode === "undefined") {
      throw new Error("The QR code library did not load. Check your internet connection and try again.");
    }

    qrOutput.innerHTML = "";
    new QRCode(qrOutput, {
      text: currentUrl,
      width: 220,
      height: 220,
      colorDark: "#17251d",
      colorLight: "#ffffff",
      correctLevel: QRCode.CorrectLevel.H
    });

    shownUrl.textContent = currentUrl;
    result.hidden = false;
  } catch (error) {
    result.hidden = true;
    errorMessage.textContent = error.message;
  }
});

downloadButton.addEventListener("click", () => {
  const canvas = qrOutput.querySelector("canvas");
  const image = qrOutput.querySelector("img");
  const imageUrl = canvas
    ? canvas.toDataURL("image/png")
    : image?.src;

  if (!imageUrl) return;

  const downloadLink = document.createElement("a");
  downloadLink.href = imageUrl;
  downloadLink.download = "quick-qr-code.png";
  document.body.appendChild(downloadLink);
  downloadLink.click();
  downloadLink.remove();
});

copyButton.addEventListener("click", async () => {
  if (!currentUrl) return;

  try {
    await navigator.clipboard.writeText(currentUrl);
    copyButton.textContent = "Copied!";
  } catch {
    copyButton.textContent = "Copy not available";
  }

  window.setTimeout(() => {
    copyButton.textContent = "Copy URL";
  }, 1600);
});
