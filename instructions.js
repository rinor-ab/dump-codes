## D'abord tu ajoutes le code suivant tout en haut du script pour déclarer les constantes des images ##
--------------------------------------------------------------------------------------------------------
const IMAGE_IDS = {
  category: {
    "Quadrant I": "1S11Fe17Ai7P2ufYGbKYSkLt9yJ9xZ3Mq",
    "Quadrant II": "18MLRElNP1_6JFQ5o2dZHauq4lAfZccbr",
    "Quadrant III": "1PHr4sfPjFNquvF3HBbe_4rHrQlxK2m9W",
    "Quadrant IV": "1BCDW0ApcBKkrdXrLpvEXfzI0o2nuaKN1"
  },
  class: {
    "Quadrant I-A": "1ddeO2kYngdwIiJZuAHh-Tobnb8OKOmt-",
    "Quadrant I-B": "1GoVriEqw5hXtUO-zoV5XAVuP4pZufboG",
    "Quadrant I-C": "1U4OWLgqWDopC_Bh5Dzc02AI5IL1d-pSz",
    "Quadrant I-D": "1NF1-7to_akEUzIh_uyYY9Ur8GJhucwex",
    "Quadrant II-A": "1Qde58f-Dk6qbeWbAWp5ils1UmsMCRyaE",
    "Quadrant II-B": "1knc2fqbinpzU_txusa1kieTHCAz1isQy",
    "Quadrant II-C": "1h9FUf1ODMHdDDvAKG4uh9dd5psm0v8Yv",
    "Quadrant II-D": "1GcUskyo9qvVMiW3eSDsceM7QY5R-23Js",
    "Quadrant III-A": "1ZFQflaz_v-LVe_lB23u0tGcLukXIYMpC",
    "Quadrant III-B": "1_cvGDP-oK3wYo9Vc-CAuPWFsfo4AvDlZ",
    "Quadrant III-C": "1koa_yDjJTRbJtFgxHxyTftz7MIq2I_My",
    "Quadrant III-D": "1jhhCt9mbwMIsJvCY-CDJ4JGOLWcQRLRi",
    "Quadrant IV-A": "1RY6e27iR1AxRoJakc1sC9CHMAcUiwSfs",
    "Quadrant IV-B": "1Zs2V313F-RCbJVAgUSiDoj-uW687CB51",
    "Quadrant IV-C": "1Bbi7cLnepLhzgg2PmUpJp8SHK5d-ZPJU",
    "Quadrant IV-D": "1Mzkex55ZyGkgyH7RZZVol94boQk60JIn"
  }
};

## Ensuite tu ajoutes cette fonction juste après celle-ci function getEmpfehlung_(nwu, nfa) : ##
-------------------------------------------------------------------------------------------------

function insertImageByPlaceholder_(body, placeholder, imageId) {
  var found = body.findText(placeholder);
  if (!found) return;

  var textElement = found.getElement();
  
  // 1. Get the Paragraph (Text is always inside a Paragraph)
  var paragraph = textElement.getParent().asParagraph();
  
  // 2. Get the Container (This is the Table Cell)
  var container = paragraph.getParent();

  // 3. Find where the paragraph is inside the Table Cell
  // We need this index so we can put the image exactly there
  var index = container.getChildIndex(paragraph);

  // 4. Insert the Image into the Table Cell (as a sibling to the text)
  var imgBlob = DriveApp.getFileById(imageId).getBlob();
  var img = container.insertImage(index + 1, imgBlob);

  // --- RESIZE LOGIC (Max Width 300 for Table Columns) ---
  var maxWidth = 300; 
  var originalWidth = img.getWidth();
  if (originalWidth > maxWidth) {
    var scale = maxWidth / originalWidth;
    img.setWidth(maxWidth).setHeight(img.getHeight() * scale);
  }

  // --- CENTER ALIGNMENT ---
  var attr = img.getAttributes();
  attr[DocumentApp.Attribute.HORIZONTAL_ALIGNMENT] = DocumentApp.HorizontalAlignment.CENTER;
  img.setAttributes(attr);

  // 5. Clean up: Remove the original text tag
  textElement.removeFromParent();
  
  // Optional: If the paragraph is now empty, remove it to avoid extra whitespace
  if (paragraph.getText().trim() === "") {
    paragraph.removeFromParent();
  }
}
