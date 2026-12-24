#!/usr/bin/env node
import { start } from './src/main.js';

start(new URL('./', import.meta.url));
