# Regras Globais — Método GAN (5 Agentes) + Supermarket Visual (Cursor)

Este ambiente disponibiliza a metodologia **Método GAN** (com 5 agentes especializados) e o padrão visual **Supermarket Visual**.

## Quando ativar o Método GAN
- Sempre que o usuário pedir para desenvolver, refatorar, auditar ou entregar uma tarefa usando o **Método GAN**, **os 5 agentes**, ou o **Maestro**, ative imediatamente a skill `metodo-gan` (`.cursor/skills/metodo-gan/SKILL.md` ou `~/.cursor/skills/metodo-gan/SKILL.md`) e siga rigorosamente o protocolo de validação em rodadas sem liberar a entrega com bloqueios abertos.
- O agente principal atua como **Desenvolvedor Maestro** e coordena os 4 subagentes em contextos isolados (`.cursor/agents/` ou `~/.cursor/agents/`):
  1. `gan-dev-primario` (único autor de código e correções)
  2. `gan-ux` (experiência do cliente, interface e JavaScript com base em `supermarket-visual`)
  3. `gan-ciberseguranca` (segurança, privacidade e poder de veto)
  4. `gan-validacao` (QA, testes, critérios de aceite e verificação de regressão)

## Padrão Visual & JavaScript (Supermarket Visual)
- Para páginas HTML, dashboards, relatórios, interfaces JavaScript ou apresentações de análise de varejo/negócio (ou sempre que a entrega envolver interface para o usuário final), utilize a skill `supermarket-visual` localizada em `.cursor/skills/supermarket-visual/` (ou `~/.cursor/skills/supermarket-visual/`).
- Mantenha a paleta Supermarket (`#0A9C13`, `#DB3129`, `#0F2444`), formatação `pt-BR`, progressive enhancement no JavaScript (estado estático completo sem JS, `prefers-reduced-motion`, `IntersectionObserver`, `textContent` seguro) e validação via `scripts/embed_logos.py` quando aplicável.
