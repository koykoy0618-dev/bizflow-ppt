# bizflow-ppt

아무 PowerPoint(.pptx)를 BizFlow 스타일(제목바·푸터·로고·표·카드·글꼴)로 바꿔 주는 [Claude Code](https://claude.com/claude-code) 스킬입니다.

## 설치

```bash
git clone https://github.com/koykoy0618-dev/bizflow-ppt ~/.claude/skills/bizflow-ppt
pip3 install --user python-pptx
```

## 사용

Claude Code에서 `/bizflow-ppt` 를 입력하고 변환할 파일을 알려 주세요. 직접 실행할 수도 있습니다.

```bash
python3 ~/.claude/skills/bizflow-ppt/scripts/restyle.py "입력.pptx" -o "출력_BizFlow.pptx"
```

- 원본 파일은 수정하지 않고 새 파일로 저장합니다.
- 끝에 `WARN` 줄이 나오면 사람이 손봐야 하는 슬라이드입니다.
- 슬라이드 미리보기: `python3 scripts/preview.py 결과.pptx <출력폴더> 1 3 5` (macOS `qlmanage` 사용)

자세한 동작과 스타일 규격은 [SKILL.md](SKILL.md), [reference/style-spec.md](reference/style-spec.md)를 보세요.

## 구성

| 경로 | 내용 |
|---|---|
| `SKILL.md` | 스킬 정의와 작업 순서 |
| `scripts/` | 변환기(`restyle.py`), 스타일 유틸, 미리보기 |
| `reference/` | 스타일 규격 |
| `template/BizFlow_Template.pptx` | 기준 템플릿 |

## 라이선스

코드와 문서는 [MIT License](LICENSE)로 공개합니다.

**`template/BizFlow_Template.pptx`(BizFlow 로고·"Proprietary and Confidential" 푸터 포함)는 BizFlow 소유이며 이 라이선스의 대상이 아닙니다.** 이 파일을 복사·수정·재배포할 권리는 MIT 라이선스로 허용되지 않으며, 사용하려면 BizFlow의 허락이 필요합니다.
