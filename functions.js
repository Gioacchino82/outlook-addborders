function addBorders(event) {
  Office.context.mailbox.item.body.getAsync("html", function (result) {
    if (result.status === Office.AsyncResultStatus.Succeeded) {
      let body = result.value;

      // Trova la firma (puoi cambiare la stringa se la tua firma è diversa)
      let signatureIndex = body.indexOf("Best regards/Saluti");

      let mainPart, signaturePart;
      if (signatureIndex > -1) {
        mainPart = body.substring(0, signatureIndex);
        signaturePart = body.substring(signatureIndex);
      } else {
        mainPart = body;
        signaturePart = "";
      }

      
      // Aggiunge border alle immagini solo nel corpo
      let updatedMain = mainPart.replace(/<img(.*?)>/g, function(match, p1) {
        // Escludi immagine firma se ha queste dimensioni
        if (p1.includes('width="192"') && p1.includes('height="78"')) {
          return match;
        }

        if (p1.includes("style=")) {
          return `<img${p1.replace(/style=["'](.*?)["']/, 'style="$1; border:1px solid black;"')}>`;
        } else {
          return `<img${p1} style="border:1px solid black;">`;
        }
      });

      let updatedBody = updatedMain + signaturePart;

      Office.context.mailbox.item.body.setAsync(
        updatedBody,
        { coercionType: "html" },
        function () {
          if (event) event.completed();
        }
      );
    } else {
      console.error(result.error);
      if (event) event.completed();
    }
  });
}

// Associa la funzione al comando di Outlook
if (Office && Office.actions) {
  Office.actions.associate("addBorders", addBorders);
}
