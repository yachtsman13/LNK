#!/usr/bin/env bash
# Подготовка окружения рабочего пространства ЛНК.
#
# Запускается один раз при создании контейнера из .devcontainer/devcontainer.json
# (postCreateCommand). Скрипт идемпотентен: уже выполненные шаги пропускаются,
# поэтому его можно перезапускать вручную внутри рабочего пространства:
#
#   bash scripts/setup_workspace.sh
#
# Контракт окружения, на который рассчитывают проверки:
#   CHROME     — путь к исполняемому файлу Chromium (scripts/проверка_программы.js)
#   playwright — глобальный npm-пакет ($(npm root -g)/playwright)

set -uo pipefail

REPO_ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
PW_BROWSERS="${PLAYWRIGHT_BROWSERS_PATH:-/opt/pw-browsers}"
CHROME_LINK="${CHROME:-${PW_BROWSERS}/chromium}"

# В контейнере работаем от пользователя node, привилегированные шаги — через sudo.
if [ "$(id -u)" -eq 0 ]; then
  SUDO=()
else
  SUDO=(sudo)
fi

# Глобальный bin npm может отсутствовать в PATH, поэтому CLI playwright ищем явно.
PW_CLI="playwright"
if NPM_PREFIX="$(npm prefix -g 2>/dev/null)" && [ -x "${NPM_PREFIX}/bin/playwright" ]; then
  PW_CLI="${NPM_PREFIX}/bin/playwright"
fi

FAILED=()

log() { printf '\n==> %s\n' "$*"; }
ok() { printf '    уже готово: %s\n' "$*"; }
fail() { printf '    [ОШИБКА] %s\n' "$*"; FAILED+=("$*"); }

# Каталог браузеров должен принадлежать текущему пользователю: playwright
# скачивает Chromium от имени node, без sudo.
prepare_browsers_dir() {
  log "1/6 Каталог браузеров ${PW_BROWSERS}"
  if ! "${SUDO[@]}" mkdir -p "${PW_BROWSERS}"; then
    fail "не удалось создать ${PW_BROWSERS}"
    return 1
  fi
  "${SUDO[@]}" chown -R "$(id -u):$(id -g)" "${PW_BROWSERS}" \
    || fail "не удалось сменить владельца ${PW_BROWSERS}"
}

# Глобальный npm-пакет playwright: проверки подключают его по PW_PATH.
install_playwright_pkg() {
  log "2/6 npm-пакет playwright"
  local root
  root="$(npm root -g 2>/dev/null)"
  if [ -n "${root}" ] && [ -d "${root}/playwright" ]; then
    ok "${root}/playwright"
    return 0
  fi
  npm install -g playwright || fail "npm install -g playwright"
}

# Системные библиотеки Chromium. install-deps сам вызывает apt-get update,
# поэтому отдельный update перед ним не нужен.
install_system_deps() {
  log "3/6 Системные зависимости Chromium"
  if [ "${PW_CLI}" = "playwright" ] && ! command -v playwright >/dev/null 2>&1; then
    fail "CLI playwright не найден — системные зависимости не установлены"
  else
    "${SUDO[@]}" env "PATH=${PATH}" "${PW_CLI}" install-deps chromium \
      || fail "${PW_CLI} install-deps chromium"
  fi
  if dpkg -s unzip >/dev/null 2>&1; then
    ok "unzip"
  else
    "${SUDO[@]}" apt-get update -qq && "${SUDO[@]}" apt-get install -y -qq unzip \
      || fail "apt-get install unzip"
  fi
}

# Сам браузер скачивается один раз в ${PW_BROWSERS}. Симлинк ${CHROME_LINK} —
# это путь из переменной CHROME, на него рассчитывают проверки.
install_chromium() {
  log "4/6 Браузер Chromium"
  if [ -x "${CHROME_LINK}" ]; then
    ok "${CHROME_LINK}"
    return 0
  fi
  PLAYWRIGHT_BROWSERS_PATH="${PW_BROWSERS}" "${PW_CLI}" install chromium \
    || fail "${PW_CLI} install chromium"

  local bin
  bin="$(find "${PW_BROWSERS}" -type f -name chrome | head -n 1)"
  if [ -z "${bin}" ]; then
    fail "не найден бинарник chrome в ${PW_BROWSERS}"
    return 1
  fi
  chmod +x "${bin}" 2>/dev/null || true
  rm -f "${CHROME_LINK}"
  ln -s "${bin}" "${CHROME_LINK}" || { fail "не удалось создать ${CHROME_LINK}"; return 1; }
  printf '    %s -> %s\n' "${CHROME_LINK}" "${bin}"
}

# Python-пакеты: единственный источник версий — requirements.txt.
install_python_deps() {
  log "5/6 Python-пакеты из requirements.txt"
  if python3 -c "import openpyxl, docx, pymupdf" >/dev/null 2>&1; then
    ok "openpyxl, python-docx, pymupdf"
    return 0
  fi
  if [ ! -f "${REPO_ROOT}/requirements.txt" ]; then
    fail "не найден ${REPO_ROOT}/requirements.txt"
    return 1
  fi
  python3 -m pip install --quiet -r "${REPO_ROOT}/requirements.txt" \
    || python3 -m pip install --quiet --user --break-system-packages -r "${REPO_ROOT}/requirements.txt" \
    || python3 -m pip install --quiet --break-system-packages -r "${REPO_ROOT}/requirements.txt" \
    || fail "pip install -r requirements.txt"
}

# Итоговая проверка: всё, что нужно проверкам, должно быть на месте.
verify() {
  log "6/6 Проверка окружения"
  local npm_root
  npm_root="$(npm root -g 2>/dev/null)"
  if [ -n "${npm_root}" ] && node -e "require(process.argv[1])" "${npm_root}/playwright" >/dev/null 2>&1; then
    ok "модуль playwright подключается"
  else
    fail "модуль playwright не подключается"
  fi
  if [ -x "${CHROME_LINK}" ]; then
    ok "Chromium ${CHROME_LINK}"
  else
    fail "Chromium недоступен: ${CHROME_LINK}"
  fi
  if python3 -c "import openpyxl, docx, pymupdf" >/dev/null 2>&1; then
    ok "Python-пакеты"
  else
    fail "Python-пакеты не импортируются"
  fi
}

prepare_browsers_dir
install_playwright_pkg
install_system_deps
install_chromium
install_python_deps
verify

if [ "${#FAILED[@]}" -gt 0 ]; then
  printf '\nОкружение подготовлено с ошибками (%d):\n' "${#FAILED[@]}"
  printf '  - %s\n' "${FAILED[@]}"
  printf 'Повторить: bash scripts/setup_workspace.sh\n'
  exit 1
fi

printf '\nОкружение готово, проверки можно запускать.\n'
