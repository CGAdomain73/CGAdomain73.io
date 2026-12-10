// Transcription locale (Whisper) exécutée dans un worker pour ne pas bloquer l'écran.
import { pipeline, env } from 'https://cdn.jsdelivr.net/npm/@huggingface/transformers@3.7.2/dist/transformers.min.js';
env.allowLocalModels = false;

let asr = null, loadedModel = null;
const files = {};

async function ensureModel(model){
  if (asr && loadedModel === model) return;
  asr = null;
  asr = await pipeline('automatic-speech-recognition', model, {
    progress_callback: p => {
      if (p.status === 'progress' && p.total){
        files[p.file] = { loaded: p.loaded, total: p.total };
        let l = 0, t = 0;
        for (const k in files){ l += files[k].loaded; t += files[k].total; }
        self.postMessage({ type: 'progress', pct: Math.round(100 * l / t) });
      }
    }
  });
  loadedModel = model;
  self.postMessage({ type: 'ready', model });
}

self.onmessage = async e => {
  const { type, id, model, audio } = e.data;
  try {
    await ensureModel(model);
    if (type === 'load'){ self.postMessage({ type: 'loaded', id }); return; }
    const out = await asr(audio, { language: 'french', task: 'transcribe', chunk_length_s: 30, stride_length_s: 5 });
    self.postMessage({ type: 'result', id, text: (out.text || '').trim() });
  } catch (err){
    self.postMessage({ type: 'error', id, message: String((err && err.message) || err) });
  }
};
