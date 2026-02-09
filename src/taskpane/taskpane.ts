import { AIService } from '../services/ai-service';

// Initialize Office
Office.onReady((info) => {
  if (info.host === Office.HostType.Word) {
    initializeApp();
  }
});

let aiService: AIService;
let pendingResult: string | null = null;

function initializeApp() {
  aiService = new AIService();
  
  // Action buttons
  document.getElementById('btn-rewrite')?.addEventListener('click', () => processAction('rewrite'));
  document.getElementById('btn-grammar')?.addEventListener('click', () => processAction('grammar'));
  document.getElementById('btn-summarize')?.addEventListener('click', () => processAction('summarize'));
  document.getElementById('btn-expand')?.addEventListener('click', () => processAction('expand'));
  
  // Tone buttons
  document.getElementById('btn-formal')?.addEventListener('click', () => processAction('tone', 'formal'));
  document.getElementById('btn-casual')?.addEventListener('click', () => processAction('tone', 'casual'));
  document.getElementById('btn-professional')?.addEventListener('click', () => processAction('tone', 'professional'));
  
  // Custom prompt
  document.getElementById('btn-custom')?.addEventListener('click', () => {
    const input = document.getElementById('custom-input') as HTMLTextAreaElement;
    if (input.value.trim()) {
      processAction('custom', input.value);
    }
  });
  
  // Preview actions
  document.getElementById('btn-accept')?.addEventListener('click', acceptChanges);
  document.getElementById('btn-reject')?.addEventListener('click', rejectChanges);
}

async function processAction(action: string, param?: string) {
  try {
    showStatus('Reading selection...');
    
    const selectedText = await getSelectedText();
    
    if (!selectedText || selectedText.trim().length === 0) {
      showStatus('Please select some text first');
      setTimeout(hideStatus, 2000);
      return;
    }
    
    showStatus('Processing with AI...');
    
    const result = await aiService.process(action, selectedText, param);
    
    hideStatus();
    showPreview(result);
    
  } catch (error) {
    console.error('Error processing action:', error);
    showStatus('Error: ' + (error as Error).message);
    setTimeout(hideStatus, 3000);
  }
}

async function getSelectedText(): Promise<string> {
  return Word.run(async (context) => {
    const selection = context.document.getSelection();
    selection.load('text');
    await context.sync();
    return selection.text;
  });
}

async function replaceSelectedText(newText: string): Promise<void> {
  return Word.run(async (context) => {
    const selection = context.document.getSelection();
    selection.insertText(newText, Word.InsertLocation.replace);
    await context.sync();
  });
}

function showStatus(message: string) {
  const statusEl = document.getElementById('status');
  const statusText = document.getElementById('status-text');
  
  if (statusEl && statusText) {
    statusText.textContent = message;
    statusEl.classList.remove('hidden');
  }
}

function hideStatus() {
  document.getElementById('status')?.classList.add('hidden');
}

function showPreview(text: string) {
  pendingResult = text;
  
  const previewEl = document.getElementById('preview');
  const contentEl = document.getElementById('preview-content');
  
  if (previewEl && contentEl) {
    contentEl.textContent = text;
    previewEl.classList.remove('hidden');
  }
}

function hidePreview() {
  document.getElementById('preview')?.classList.add('hidden');
  pendingResult = null;
}

async function acceptChanges() {
  if (pendingResult) {
    try {
      await replaceSelectedText(pendingResult);
      hidePreview();
    } catch (error) {
      console.error('Error replacing text:', error);
      showStatus('Error applying changes');
      setTimeout(hideStatus, 2000);
    }
  }
}

function rejectChanges() {
  hidePreview();
}

// Export for commands.ts
export { getSelectedText, replaceSelectedText };
