function generateDocumentHash() {
  var doc = SpreadsheetApp.getActiveSpreadsheet();
  var content = doc.getId() + doc.getName() + doc.getOwner().getEmail();
  var hash = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, content, Utilities.Charset.UTF_8);
  var hashString = hash.map(function(byte) {
    return ('0' + (byte & 0xFF).toString(16)).slice(-2);
  }).join('');
  return hashString;
}

function verifyDocumentHash(currentHash) {
  // Заполните реальным hash перед рабочим запуском.
  var expectedHash = "__EXPECTED_DOCUMENT_HASH__";
  return currentHash === expectedHash;
}

function validateDocumentBeforeExecution() {
  var currentHash = generateDocumentHash();
  if (!verifyDocumentHash(currentHash)) {
    SpreadsheetApp.getUi().alert("Документ не является оригиналом! Выполнение остановлено.");
    return false;
  }

  return true;
}
