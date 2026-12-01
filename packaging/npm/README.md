# @wmxe/claude-hands

Windows 프로그램 창 하나를 배경에서 읽고 조작하는 MCP 서버입니다. 창이 최소화되거나 가려져 있어도 되고, 마우스 커서와 키보드 포커스를 가져가지 않습니다.

64비트 Windows 전용입니다. 꾸러미 안에 python.org 의 서명된 임베드용 Python 과 필요한 꾸러미가 들어 있어, PC 에 Python 을 따로 깔지 않아도 됩니다.

## 등록

```
claude mcp add -s user claude-hands -- npx -y @wmxe/claude-hands@VERSION
```

## 명령

| 명령 | 하는 일 |
|---|---|
| `claude-hands` | MCP 서버 (stdio). `--read-only` 를 붙이면 읽기만 합니다 |
| `claude-hands doctor` | 환경 진단 |
| `claude-hands python <스크립트> …` | 묶음 Python 으로 스크립트 실행 (`import claude_hands` 가 됩니다) |
| `claude-hands --version` | 꾸러미 판 |

원본: https://github.com/wonmukoh/Claude-hands
