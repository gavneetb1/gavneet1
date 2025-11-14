// Office.onReady((info) => {
//   if (info.host === Office.HostType.Word) {
//     document.getElementById("add-signature")!.onclick = runDefaultSignature;
//     document.getElementById("add-custom-signature")!.onclick = runCustomSignature;
//     document.getElementById("open-dialog")!.onclick = openDialog;
//   }
// });

// export async function runDefaultSignature() {
//   await Word.run(async (context) => {
//     const namePara = context.document.body.insertParagraph("Gavneet Bhandal", Word.InsertLocation.end);
//     const schoolPara = context.document.body.insertParagraph("UW Engineering", Word.InsertLocation.end);

//     namePara.font.color = "purple";
//     namePara.font.italic = true;

//     schoolPara.font.color = "purple";
//     schoolPara.font.italic = true;

//     await context.sync();
//   });
// }

// export async function runCustomSignature() {
//   const name = (document.getElementById("custom-name") as HTMLInputElement).value;
//   const school = (document.getElementById("custom-school") as HTMLInputElement).value;

//   if (!name || !school) {
//     alert("Please enter both name and school.");
//     return;
//   }

//   await insertSignature(name, school);
// }

// function openDialog() {
//   Office.context.ui.displayDialogAsync(
//     window.location.origin + "/dialog.html",
//     { height: 40, width: 30 },
//     function (asyncResult) {
//       const dialog = asyncResult.value;
//       dialog.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => {
//         if ("message" in arg) {
//           const [name, school] = arg.message.split("|");
//           insertSignature(name, school);
//           dialog.close();
//         }
//       });
//     }
//   );
// }

// async function insertSignature(name: string, school: string) {
//   await Word.run(async (context) => {
//     const namePara = context.document.body.insertParagraph(name, Word.InsertLocation.end);
//     const schoolPara = context.document.body.insertParagraph(school, Word.InsertLocation.end);

//     namePara.font.color = "purple";
//     namePara.font.italic = true;

//     schoolPara.font.color = "purple";
//     schoolPara.font.italic = true;

//     await context.sync();
//   });
// }

Office.onReady((info) => {
  if (info.host === Office.HostType.Word) {
    document.getElementById("add-signature")!.onclick = runDefaultSignature;
    document.getElementById("add-custom-signature")!.onclick = runCustomSignature;
    document.getElementById("open-dialog")!.onclick = openDialog;
  }
});

export async function runDefaultSignature() {
  await Word.run(async (context) => {
    const namePara = context.document.body.insertParagraph("Gavneet Bhandal", Word.InsertLocation.end);
    const schoolPara = context.document.body.insertParagraph("UW Engineering", Word.InsertLocation.end);

    namePara.font.color = "purple";
    namePara.font.italic = true;

    schoolPara.font.color = "purple";
    schoolPara.font.italic = true;

    await context.sync();
  });
}

export async function runCustomSignature() {
  const name = (document.getElementById("custom-name") as HTMLInputElement).value;
  const school = (document.getElementById("custom-school") as HTMLInputElement).value;

  if (!name || !school) {
    alert("Please enter both name and school.");
    return;
  }

  await insertSignature(name, school, "formal");
}

function openDialog() {
  Office.context.ui.displayDialogAsync(
    window.location.origin + "/dialog.html",
    { height: 40, width: 30 },
    function (asyncResult) {
      const dialog = asyncResult.value;
      dialog.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => {
        if ("message" in arg) {
          const [name, school, style] = arg.message.split("|");
          insertSignature(name, school, style);
          dialog.close();
        }
      });
    }
  );
}

async function insertSignature(name: string, school: string, style: string = "formal") {
  await Word.run(async (context) => {
    let namePara, schoolPara;
    if (style === "formal") {
      namePara = context.document.body.insertParagraph(name, Word.InsertLocation.end);
      schoolPara = context.document.body.insertParagraph(school, Word.InsertLocation.end);
      namePara.font.bold = true;
      namePara.font.color = "purple";
      namePara.font.italic = true;
      schoolPara.font.color = "purple";
      schoolPara.font.italic = true;
    } else if (style === "casual") {
      namePara = context.document.body.insertParagraph(`${name} 😊`, Word.InsertLocation.end);
      schoolPara = context.document.body.insertParagraph(school, Word.InsertLocation.end);
      namePara.font.color = "green";
      schoolPara.font.color = "green";
    } else if (style === "academic") {
      namePara = context.document.body.insertParagraph(`${name},`, Word.InsertLocation.end);
      schoolPara = context.document.body.insertParagraph(school, Word.InsertLocation.end);
      namePara.font.color = "blue";
      schoolPara.font.color = "#004080";
    } else {
      // fallback
      namePara = context.document.body.insertParagraph(name, Word.InsertLocation.end);
      schoolPara = context.document.body.insertParagraph(school, Word.InsertLocation.end);
    }
    await context.sync();
  });
}

(window as any).Microsoft = (window as any).Microsoft || {};
(window as any).Microsoft.Office = (window as any).Microsoft.Office || {};
(window as any).Microsoft.Office.Addin = (window as any).Microsoft.Office.Addin || {};
(window as any).Microsoft.Office.Addin.openSignatureDialog = async function () {
  openDialog(); // or your dialog-opening function
  return "Signature dialog opened.";
};