.PHONY: help dev serve build test

PORT ?= 8000

help:
	@printf "Commandes disponibles :\n"
	@printf "  make dev    Compile Tailwind en continu et lance le serveur de test.\n"
	@printf "  make serve  Lance le serveur statique sur http://localhost:$(PORT).\n"
	@printf "  make build  Compile la feuille CSS de production.\n"
	@printf "  make test   Lance les tests Python.\n"

dev:
	@npm run site & css_pid=$$!; trap 'kill $$css_pid' EXIT INT TERM; python3 -m http.server $(PORT) --directory docs

serve:
	@python3 -m http.server $(PORT) --directory docs

build:
	@npm run build

test:
	@npm run test
