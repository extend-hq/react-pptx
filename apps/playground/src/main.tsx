import { StrictMode, useState } from 'react';
import { createRoot } from 'react-dom/client';
import { ThemeProvider } from 'next-themes';
import '@extend-ai/react-pptx/styles.css';
import { TooltipProvider } from '@/components/ui/tooltip';
import { App } from './App';
import './index.css';
import { Skin, initialSkin, type SkinName } from './skins/skin';

function Playground() {
  const [name, setName] = useState(initialSkin);
  function changeSkin(next: SkinName) {
    const url = new URL(window.location.href);
    if (next === 'default') url.searchParams.delete('skin');
    else url.searchParams.set('skin', next);
    window.history.replaceState(window.history.state, '', url);
    setName(next);
  }
  return (
    <ThemeProvider
      attribute="class"
      defaultTheme="light"
      forcedTheme={name === 'default' ? undefined : 'light'}
      disableTransitionOnChange
      enableSystem={false}
    >
      <TooltipProvider delay={400}>
        <Skin name={name} onNameChange={changeSkin}>
          <App />
        </Skin>
      </TooltipProvider>
    </ThemeProvider>
  );
}

createRoot(document.getElementById('root')!).render(
  <StrictMode>
    <Playground />
  </StrictMode>,
);
