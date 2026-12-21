// Controlled worker entry. The normal payload never imports the recorder.
import { measuredEntry } from './metered-payload';

export const run = measuredEntry('synthetic');
