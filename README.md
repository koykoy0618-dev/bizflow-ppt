# bizflow-ppt

아무 PowerPoint(.pptx)를 BizFlow 스타일(제목바·푸터·로고·표·카드·글꼴)로 바꿔 주는 [Claude Code](https://claude.com/claude-code) 스킬입니다.

## 설치 (플러그인)

Claude Code에서:

```
/plugin marketplace add koykoy0618-dev/bizflow-ppt
/plugin install bizflow-ppt@bizflow-ppt
```

그리고 터미널에서 한 번:

```bash
pip3 install --user python-pptx
```

설치 후 Claude Code를 다시 시작하고 `/bizflow-ppt` 와 함께 변환할 `.pptx` 경로를 알려 주세요.

업데이트: `/plugin marketplace update bizflow-ppt`

## 사용

- 변환기 직접 실행: `python3 <스킬 폴더>/scripts/restyle.py "입력.pptx" -o "출력_BizFlow.pptx"`
- 원본 파일은 수정하지 않고 새 파일로 저장합니다.
- 끝에 `WARN` 줄이 나오면 사람이 손봐야 하는 슬라이드입니다.
- 슬라이드 미리보기: `scripts/preview.py` (macOS `qlmanage` 사용)

자세한 동작과 스타일 규격은 [SKILL.md](skills/bizflow-ppt/SKILL.md), [style-spec.md](skills/bizflow-ppt/reference/style-spec.md)를 보세요.

## 구성

| 경로 | 내용 |
|---|---|
| `.claude-plugin/` | 플러그인·마켓플레이스 정의 |
| `skills/bizflow-ppt/SKILL.md` | 스킬 정의와 작업 순서 |
| `skills/bizflow-ppt/scripts/` | 변환기(`restyle.py`), 스타일 유틸, 미리보기 |
| `skills/bizflow-ppt/reference/` | 스타일 규격 |
| `skills/bizflow-ppt/template/BizFlow_Template.pptx` | 기준 템플릿 |

## 라이선스

코드와 문서는 [MIT License](LICENSE)로 공개합니다.

**`skills/bizflow-ppt/template/BizFlow_Template.pptx`(BizFlow 로고·"Proprietary and Confidential" 푸터 포함)는 BizFlow 소유이며 이 라이선스의 대상이 아닙니다.** 이 파일을 복사·수정·재배포할 권리는 MIT 라이선스로 허용되지 않으며, 사용하려면 BizFlow의 허락이 필요합니다.
