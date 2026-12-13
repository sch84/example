// ElevenLabs Studio(오디오북) 업로드용 대본 docx 생성
// 본문에는 낭독할 문장과 오디오 태그만 넣는다 (제목·설명을 넣으면 그대로 읽힘)
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun } = require("docx");

const scenes = [
  // 1. 여는 인사
  [
    "[softly, calm and warm] 안녕하세요, 친구들.",
    "[softly] 오늘 밤도 이불 속에 쏙 들어갔나요?",
    "[whispers] 눈을 살며시 감고... 숨을 천천히 쉬어 봐요.",
    "[softly] 오늘은 아주 추운 겨울밤, 따끈따끈한 팥죽 이야기를 들려줄게요.",
    "[gently] 제목은... [pause] 팥죽 할멈과 호랑이예요. [long pause]",
  ],
  // 2. 산골 마을의 할머니
  [
    "[softly, storytelling] 옛날 옛날, 깊은 산골 마을에... 마음씨 고운 할머니 한 분이 살았어요.",
    "[warmly] 할머니는 팥죽을 아주아주 맛있게 끓여서, 사람들은 할머니를 \"팥죽 할멈\"이라고 불렀대요.",
    "[softly] 할머니는 봄이 오면 작은 밭에 팥을 심고, 날마다 호미로 콕콕... 밭을 정성껏 맸어요. [long pause]",
  ],
  // 3. 호랑이가 나타났어요
  [
    "[softly] 그러던 어느 날이었어요.",
    "[whispers, a little mysterious] 할머니가 밭을 매고 있는데, 숲속에서... 바스락... 바스락... 소리가 났어요.",
    "[softly] 커다란 호랑이 한 마리가, 어슬렁어슬렁 걸어 나왔지요.",
    "[low playful growl] \"어흥, 할멈. [short pause] [playfully gruff] 배가 고프니 할멈을 잡아먹어야겠다.\" [long pause]",
  ],
  // 4. 할머니의 약속
  [
    "[softly] 할머니는 깜짝 놀랐지만, 차분하게 말했어요.",
    "[gently, calm] \"호랑이야, 호랑이야. 이 밭을 다 매서 팥을 거두면, 동짓날에 팥죽을 쑤어 실컷 먹고 나서... 그때 잡아먹으렴.\"",
    "[softly] 호랑이는 고개를 갸웃하더니,",
    "[curious, playfully gruff] \"팥죽까지 먹은 할멈이라... 그거 좋겠다.\"",
    "[softly] 하고는, 산으로 어슬렁어슬렁 돌아갔어요. [long pause]",
  ],
  // 5. 동짓날 밤
  [
    "[softly, slowly] 시간이 흘러, 어느새 동짓날이 되었어요.",
    "[gently] 동짓날은... 일 년 중에 밤이 가장 긴 날이에요.",
    "[warmly] 할머니는 커다란 가마솥에 팥죽을 보글보글 끓였어요.",
    "[softly, a little sad] 그런데 오늘 밤이면 호랑이가 온다고 생각하니, 할머니는 그만 눈물이 났어요.",
    "[sniffles] 훌쩍... [sniffles] 훌쩍... [long pause]",
  ],
  // 6. 데굴데굴 알밤
  [
    "[softly] 그때였어요.",
    "[playfully, quietly] 데굴데굴, 데굴데굴.",
    "[softly] 동그란 알밤 하나가 굴러 들어왔어요.",
    "[small cute voice] \"할머니, 할머니, 왜 울어요?\"",
    "[softly, a little sad] \"오늘 밤 호랑이가 나를 잡아먹으러 온단다.\"",
    "[small cute voice, confident] \"팥죽 한 그릇 주면, 내가 도와줄게요.\"",
    "[softly] 할머니가 팥죽 한 그릇을 주자, 알밤은 냠냠 맛있게 먹고, 아궁이 속에 쏙 숨었어요. [long pause]",
  ],
  // 7. 엉금엉금 자라
  [
    "[softly] 조금 있으니, [slowly] 엉금엉금... 엉금엉금...",
    "[softly] 자라 한 마리가 기어 들어왔어요.",
    "[slow, sleepy voice] \"할머니, 할머니, 왜 울어요?\"",
    "[softly, a little sad] \"오늘 밤 호랑이가 나를 잡아먹으러 온단다.\"",
    "[slow, sleepy voice] \"팥죽 한 그릇 주면, 내가 도와줄게요.\"",
    "[softly] 자라는 팥죽을 후루룩 먹고, 부엌 물항아리 속에 퐁당 숨었어요. [long pause]",
  ],
  // 8. 쇠똥과 송곳
  [
    "[playfully, quietly] 이번에는 미끌미끌 쇠똥이 철퍼덕 들어오고, 뾰족뾰족 송곳이 콩콩 뛰어 들어왔어요.",
    "[cheerful but quiet] \"할머니, 할머니, 왜 울어요?\"",
    "[softly, a little sad] \"오늘 밤 호랑이가 나를 잡아먹으러 온단다.\"",
    "[cheerful but quiet] \"팥죽 한 그릇씩 주면, 우리가 도와줄게요.\"",
    "[softly] 쇠똥은 부엌 바닥에 납작 엎드리고, 송곳은 그 옆에 뾰족한 끝을 위로 하고 숨었어요. [long pause]",
  ],
  // 9. 돌절구, 멍석, 지게
  [
    "[softly, slowly] 쿵... 쿵... 무거운 돌절구가 들어오고,",
    "[playfully, quietly] 돌돌돌... 멍석이 굴러 들어오고,",
    "[softly] 삐걱삐걱... 지게도 걸어 들어왔어요.",
    "[deep, slow, kind voice] \"할머니, 할머니, 왜 울어요?\"",
    "[softly, a little sad] \"오늘 밤 호랑이가 나를 잡아먹으러 온단다.\"",
    "[deep, slow, kind voice] \"팥죽 한 그릇씩 주면, 우리가 도와줄게요.\"",
    "[softly] 돌절구는 부엌문 위 시렁에 올라가 숨고, 멍석은 마당에 쫙 펼쳐지고, 지게는 대문 옆에 가만히 서 있었어요. [long pause]",
  ],
  // 10. 고요한 밤
  [
    "[whispers] 모두 제자리에 숨고 나니... 부엌은 다시 조용해졌어요.",
    "[softly, slowly] 밖에는 하얀 눈이 소복소복 내리고, 아궁이 불은 타닥타닥 타올랐어요.",
    "[warmly] 할머니는 친구들 덕분에, 조금도 무섭지 않았답니다. [long pause]",
  ],
  // 11. 호랑이가 왔어요
  [
    "[softly, a little suspenseful] 깊은 밤... 드디어 호랑이가 나타났어요.",
    "[playfully gruff] \"어흥, 할멈. 약속대로 왔다.\"",
    "[shivering, comically] \"아이고, 추워라. 우선 불 좀 쬐어야겠다.\"",
    "[softly] 호랑이가 아궁이 앞에 쪼그려 앉는 순간,",
    "[playfully] 탁! 알밤이 톡 튀어 올라, 호랑이 눈에 콩 부딪혔어요.",
    "[comically surprised, not loud] \"아이고, 눈이야!\" [long pause]",
  ],
  // 12. 첨벙, 미끌, 콕!
  [
    "[softly] 호랑이가 눈을 씻으려고 물항아리에 앞발을 넣자,",
    "[playfully] 자라가 앙! 하고 앞발을 꼭 물었어요.",
    "[comically surprised, not loud] \"아이고, 발이야!\"",
    "[playfully, quietly] 깜짝 놀라 뒷걸음질 치다가, 미끌! 쇠똥을 밟고 엉덩방아를 쿵 찧었어요.",
    "[mischievously] 그런데 그 자리에 송곳이 있었지 뭐예요.",
    "[playfully] 콕!",
    "[comically surprised, not loud] \"아이고, 엉덩이야!\" [long pause]",
  ],
  // 13. 쿵, 돌돌, 영차
  [
    "[softly] 호랑이가 허둥지둥 부엌 밖으로 뛰쳐나가려는데, 시렁 위에서 돌절구가 [playfully] 쿵! 떨어졌어요.",
    "[softly] 호랑이는 어질어질... 마당에 털썩 쓰러졌지요.",
    "[playfully, quietly] 그러자 멍석이 돌돌돌돌, 호랑이를 둘둘 말았고,",
    "[softly, rhythmic] 지게가 영차, 영차... 호랑이를 등에 지고, 저 멀리 깊은 산 너머로 데려다 놓았어요.",
    "[softly, slowly] 그 뒤로 호랑이는... 다시는 마을에 내려오지 않았대요. [long pause]",
  ],
  // 14. 따끈한 팥죽, 포근한 밤
  [
    "[warmly] 할머니는 고마운 친구들과 함께, 남은 팥죽을 따끈따끈하게 나누어 먹었어요.",
    "[gently, grateful] \"고맙다, 고마워. 너희 덕분에 살았구나.\"",
    "[softly, slowly] 일 년 중 가장 긴 밤이었지만, 할머니의 부엌은 어느 때보다 따뜻했답니다. [long pause]",
    "[softly, calm and warm] 친구들도 오늘 밤, 이 따뜻한 부엌처럼... 포근하고 깊은 잠을 자기를 바라요.",
    "[whispers] 잘 자요... [pause] 좋은 꿈 꿔요.",
  ],
];

// 문장이 붙어 읽히지 않도록 쉼 태그 자동 삽입
// - 긴 문장(태그 제외 25자 이상)의 쉼표 뒤: [short pause]
// - 한 줄 안에서 문장이 끝나고 다음 말이 이어질 때: [short pause]
// - 각 줄(문단) 끝: [pause] (이미 [long pause]/[pause]로 끝나면 생략)
function addPauses(line, isLast) {
  const plain = line.replace(/\[[^\]]*\]/g, "").trim();
  // 태그([...]) 바깥의 글자에만 적용
  let out = line.split(/(\[[^\]]*\])/).map(seg => {
    if (seg.startsWith("[")) return seg;
    if (plain.length >= 25) seg = seg.replace(/, (?=\S)/g, ", [short pause] ");
    return seg.replace(/([.?!]"?) (?=\S)/g, "$1 [short pause] ");
  }).join("");
  if (!isLast && !/\[(long )?pause\]$/.test(out)) out += " [pause]";
  return out;
}

const font = "맑은 고딕";
const children = [];
scenes.forEach((lines, i) => {
  lines.forEach((raw, j) => {
    const line = addPauses(raw, i === scenes.length - 1 && j === lines.length - 1);
    if (process.env.PRINT) console.log(line);
    children.push(new Paragraph({
      spacing: { after: 120, line: 360, before: (j === 0 && i > 0) ? 360 : 0 },
      children: [new TextRun({ text: line, font, size: 24 })],
    }));
  });
});

const doc = new Document({
  styles: { default: { document: { run: { font, size: 24 } } } },
  sections: [{
    properties: { page: { margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } },
    children,
  }],
});
Packer.toBuffer(doc).then(b => {
  fs.writeFileSync(process.argv[2], b);
  console.log("written", process.argv[2]);
});
