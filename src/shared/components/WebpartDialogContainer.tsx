export const createDialogContainer = (
  id: string = "license-dialog-container"
): HTMLDivElement => {
  let container = document.getElementById(id) as HTMLDivElement;

  if (!container) {
    container = document.createElement("div");
    container.id = id;
    document.body.appendChild(container);
  }

  return container;
};
