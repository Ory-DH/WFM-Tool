/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useEffect, useState } from 'react';
import { Terminal, Download, FileCode, CheckCircle2 } from 'lucide-react';

export default function App() {
  const [copied, setCopied] = useState(false);

  const copyToClipboard = () => {
    navigator.clipboard.writeText('pip install -r requirements.txt\npython wfm_app.py');
    setCopied(true);
    setTimeout(() => setCopied(false), 2000);
  };

  return (
    <div className="min-h-screen bg-[#0E1015] text-slate-300 font-sans flex flex-col items-center justify-center p-8">
      <div className="w-full max-w-3xl bg-[#1A1D24] border border-slate-800 rounded-2xl shadow-2xl p-10 space-y-8">
        
        <div className="flex items-center space-x-4 border-b border-slate-800 pb-6">
          <div className="p-3 bg-indigo-500/10 rounded-xl">
            <FileCode className="w-8 h-8 text-indigo-400" />
          </div>
          <div>
            <h1 className="text-2xl font-semibold text-slate-100 font-sans tracking-tight">Python IDE Configured</h1>
            <p className="text-slate-400 text-sm mt-1">Standalone WFM Desktop Application Generated</p>
          </div>
        </div>

        <div className="space-y-4">
          <p className="text-slate-300 leading-relaxed">
            The workspace has been successfully populated with your <strong>Local Python Desktop Application</strong>. 
            Because this application relies on true local hardware capabilities (CustomTkinter, Pandas, Matplotlib, and Scipy Erlang C math), it must be run exported and run locally.
          </p>
          
          <div className="bg-[#12141A] rounded-xl p-5 border border-slate-800 space-y-4 mt-6">
            <h3 className="text-sm font-medium text-slate-200 uppercase tracking-widest flex items-center">
              <Download className="w-4 h-4 mr-2 text-emerald-400" />
              Deployment Steps
            </h3>
            
            <ol className="list-decimal list-inside space-y-3 text-sm text-slate-400 ml-2">
              <li>Click the <strong>GitHub</strong> button in the top menu of this page, then click "Stage and commit all changes".</li>
              <li>Go to your newly updated GitHub repository in your browser.</li>
              <li>Click the green <strong>Code</strong> button and select <strong>Download ZIP</strong>.</li>
              <li>Extract the ZIP and <strong>replace/overwrite</strong> your entire local project folder with the new files.</li>
              <li>Open your local Visual Studio Code, open the terminal in the replaced folder, and run:</li>
            </ol>
            
            <div className="relative mt-4 group">
              <div className="absolute inset-0 bg-gradient-to-r from-indigo-500/10 to-transparent blur rounded-lg" />
              <div className="relative bg-[#0E1015] border border-slate-800 rounded-lg p-4 flex items-center justify-between">
                <div className="flex items-center font-mono text-sm text-indigo-300 space-x-3">
                  <Terminal className="w-4 h-4 text-slate-500" />
                  <div>
                    <div className="text-slate-500 mb-1"># Note: Any yellow 'PATH' warnings during pip install are completely normal and can be safely ignored.</div>
                    <div>python -m pip install -r requirements.txt</div>
                    <div className="text-slate-500 mt-2 mb-1"># Then run the application:</div>
                    <div>python wfm_app.py</div>
                  </div>
                </div>
                <button 
                  onClick={copyToClipboard}
                  className="p-2 hover:bg-slate-800 rounded-md transition-colors"
                  title="Copy commands"
                >
                  {copied ? (
                    <CheckCircle2 className="w-4 h-4 text-emerald-400" />
                  ) : (
                    <span className="text-xs font-medium text-slate-500 hover:text-slate-300">COPY</span>
                  )}
                </button>
              </div>
            </div>
          </div>
        </div>

        <div className="pt-4 flex items-center justify-between text-xs text-slate-500">
          <div>Includes: Fractional Erlang-C Runtime, Verint Parser stub, FCT Sync.</div>
          <div>Environment: Python Desktop Runtime</div>
        </div>
      </div>
    </div>
  );
}

