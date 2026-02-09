import { getAIService } from '../services/ai-service';

/**
 * Ribbon command handlers
 * These are triggered from the Word ribbon buttons
 */

// Initialize Office for commands
Office.onReady(() => {
  // Commands are ready
});

/**
 * Quick rewrite command - triggered from ribbon
 */
async function quickRewrite(event: Office.AddinCommands.Event) {
  try {
    await Word.run(async (context) => {
      const selection = context.document.getSelection();
      selection.load('text');
      await context.sync();
      
      const originalText = selection.text;
      
      if (!originalText || originalText.trim().length === 0) {
        showNotification('Please select some text first');
        event.completed();
        return;
      }
      
      const aiService = getAIService();
      const improvedText = await aiService.process('rewrite', originalText);
      
      selection.insertText(improvedText, Word.InsertLocation.replace);
      await context.sync();
      
      showNotification('Text improved!');
    });
  } catch (error) {
    console.error('Quick rewrite error:', error);
    showNotification('Error: Could not process text');
  }
  
  event.completed();
}

/**
 * Show a notification to the user
 */
function showNotification(message: string) {
  // In a real add-in, you might use Office.context.ui.displayDialogAsync
  // or a toast notification library
  console.log('Notification:', message);
  
  // For now, use the document body as a simple notification
  Word.run(async (context) => {
    // Could add a comment or use other notification methods
    await context.sync();
  });
}

// Register commands globally
Office.actions.associate('quickRewrite', quickRewrite);
