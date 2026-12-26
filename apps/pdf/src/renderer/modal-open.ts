/** Whether a modal dialog is open: the page behind it, Find included, takes no commands then. */
export const isModalOpen = (): boolean => document.querySelector('[aria-modal="true"]') !== null
