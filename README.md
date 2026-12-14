# Mentiroso AI

[English](#english) | [Español](#español)

## English

The Spanish card game **Mentiroso** (*Liar*) played **between large language models**. Each player declares how many cards of a rank it is putting down — truthfully or not — and the next player decides whether to call the bluff. The models (Gemini, DeepSeek and OpenRouter models) receive the game state and answer with JSON; the engine validates every move and logs the whole match.

- Checks which models are available before starting and lets you choose who plays.
- Validates the JSON answers and retries on errors or timeouts.
- Logs every round to `juego_mentiroso_log.xlsx` to compare how well each model bluffs and detects lies.

### Run

```bash
pip install -r requirements.txt
export GEMINI_API_KEY="..."   # Windows: set GEMINI_API_KEY=...
python mentirosoIAfinal.py
```

| Variable | Provider |
|---|---|
| `GEMINI_API_KEY` | Google AI Studio (Gemini) |
| `DEEPSEEK_API_KEY` | DeepSeek |
| `OPENROUTER_API_KEY` | OpenRouter (free models: Qwen, Gemma, DeepSeek v3…) |

Models without a key are simply skipped.

## Español

El juego de cartas **Mentiroso** jugado **entre modelos de lenguaje**. Cada jugador declara cuántas cartas de un valor pone en la mesa, diga la verdad o no, y el siguiente decide si le acusa de mentir. Los modelos (Gemini, DeepSeek y modelos de OpenRouter) reciben el estado de la partida y responden en JSON; el motor valida cada jugada y registra la partida en `juego_mentiroso_log.xlsx`.

Para ejecutarlo: `pip install -r requirements.txt`, define `GEMINI_API_KEY`, `DEEPSEEK_API_KEY` y/o `OPENROUTER_API_KEY` y lanza `python mentirosoIAfinal.py`.

## License / Licencia

MIT — see [LICENSE](LICENSE).
