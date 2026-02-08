/* global Office */

Office.onReady(() => {
    // If needed, initialization for ribbon commands
});

/**
 * Shows the task pane.
 */
function action(event: Office.AddinCommands.Event) {
    // This function is often left empty if the manifest action is ShowTaskpane
    event.completed();
}
