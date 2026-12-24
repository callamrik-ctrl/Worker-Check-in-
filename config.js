window.FATEH_TIME_CONFIG = {
  // New sheet (since Dec 24 2026): check ins go to the website, which writes them to the new worker hours sheet.
  // To go back to the old sheet: empty apiUrl (apiUrl: "") and raise the ?v= numbers in index.html.
  apiUrl: "https://fatehplumelec.com/hours/checkin.php",
  // Old sheet's Google Apps Script, kept as it was
  scriptUrl: "https://script.google.com/macros/s/AKfycbyzQvufVp_j5I26De7iGxwf5YNNMpLOcKin_Rn4mCUbWGFhxfEBnm8rNDLzxvYsk2mE/exec"
};
