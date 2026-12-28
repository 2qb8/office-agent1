# How to read the model cost line

Each recipe run shows one cost line in the desktop window and in `run.log`.
The same total goes into `report.json` under `model_cost`.

Example: `Model cost: free (bundled Qwen 3B, 3 calls)`

The run used a free route: bundled Qwen, local Ollama, the Gemini free tier
or an OpenRouter `:free` model. Three model calls ran, and the cost is zero.

Example: `Model cost: about $0.0018 (2 calls)`

The run used a paid model. Two model calls ran. The amount is an estimate
from the small price table in `agent/model_prices.json` (the table shows its
date). "About" means the price and token counts are estimates, not a bill.

If the line also says `tokens estimated`, the provider sent no token counts.
The app then estimated the counts from the text length (about 4 characters
per token).

If the line says `not known`, the model is not in the price table. The app
does not make up a price.

If the line says `free (no model calls)`, the local engine did the work and
no model was called, for example when the spec came from the job cache.

`report.json` also lists every call in `model_calls`, with the route,
provider, model name, prompt and completion tokens, and the cost for that
call.
