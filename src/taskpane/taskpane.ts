import "./excel";
import "./outlook";
import "./powerpoint";
import "./word";

// (window as any).testGlobal = "hello";

// function openSignatureDialog() {
//   const dialogUrl = new URL("/src/taskpane/dialog.html", window.location.origin).toString();
//   Office.context.ui.displayDialogAsync(dialogUrl, { height: 60, width: 40 }, (result) => {
//     if (result.status === Office.AsyncResultStatus.Succeeded) {
//       const dialog = result.value;
//       dialog.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => {
//         // Handle the message from the dialog here
//         // Example: parse the signature and insert it
//         if ('message' in arg && typeof arg.message === 'string') {
//           const [name, school, style] = arg.message.split("|");
//           // Do something with name, school, style
//         }
//         dialog.close();
//       });
//     }
//   });
// }

// // Listen for custom messages from Copilot or other automation
// window.addEventListener("message", (event) => {
//   // You can add origin checks here for security if needed
//   if (event.data && event.data.type === "open-signature-dialog") {
//     openSignatureDialog();
//   }
// });

// // Always register the Copilot handler for openSignatureDialog
// (window as any).Microsoft = (window as any).Microsoft || {};
// (window as any).Microsoft.Office = (window as any).Microsoft.Office || {};
// (window as any).Microsoft.Office.Addin = (window as any).Microsoft.Office.Addin || {};
// (window as any).Microsoft.Office.Addin.openSignatureDialog = async function () {
//   openSignatureDialog();
//   return "Signature dialog opened.";
// };