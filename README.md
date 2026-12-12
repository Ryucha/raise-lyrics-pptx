# praise-lyrics-pptx

찬양 악보(이미지/PDF)를 주면 예배용 **가사 자막 PPT**를 정해진 디자인으로 만들어 주는 Claude Code 스킬입니다.

- 어두운 배경, 가운데 큰 가사(한 장에 2~3줄), 오른쪽 위 곡 제목, 페이드 전환
- 반복되는 부분은 빼고 각 부분(1절, 후렴, 브릿지 …)을 한 번씩만 넣습니다. 예배 중에는 슬라이드 번호로 이동합니다.
- 파일 이름과 구역 이름은 악보의 곡 제목으로 정해집니다.

## 설치

```bash
git clone https://github.com/Ryucha/raise-lyrics-pptx.git ~/.claude/skills/praise-lyrics-pptx
```

업데이트:

```bash
git -C ~/.claude/skills/praise-lyrics-pptx pull
```

## 사용

Claude Code를 열고 악보 이미지를 붙여 넣은 뒤 "PPT 만들어줘"라고 하거나 `/praise-lyrics-pptx`를 입력합니다.
결과는 `~/Desktop/찬양/<곡 제목>.pptx`로 저장됩니다.

## 필요한 것

- [Claude Code](https://claude.com/claude-code)
- Python 3
- 글꼴 `나눔스퀘어_ac ExtraBold` — `fonts/NanumSquare_acEB.ttf`로 함께 들어 있습니다. 설치되어 있지 않으면 이 파일을 더블클릭해 설치하세요(없으면 다른 글꼴로 바뀌어 보입니다). 네이버 나눔글꼴이며 SIL Open Font License 1.1(`fonts/OFL.txt`)로 배포됩니다.
- PowerPoint (자동으로 여는 단계는 Mac 기준)

## 디자인 바꾸기

`template.pptx`를 교체하면 됩니다. 1번 = 빈 슬라이드, 2번 = 가사 슬라이드 구조는 유지해야 합니다.
