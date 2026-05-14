import streamlit as st
from openai import OpenAI
from docx import Document
from datetime import datetime
import io

# ====================================
# 페이지 기본 설정
# ====================================
st.set_page_config(
    page_title="PeerLog AI · 동료지원가 업무일지 어시스턴트",
    page_icon="📝",
    layout="centered",
    initial_sidebar_state="expanded"
)

# ====================================
# 커스텀 CSS - 세련된 느낌
# ====================================
st.markdown("""
<style>
    /* 메인 타이틀 */
    h1 {
        font-weight: 600;
        letter-spacing: -0.5px;
        padding-bottom: 0.3rem;
    }
    /* 본문 마크다운 */
    .stMarkdown p {
        line-height: 1.7;
    }
    /* 채팅 메시지 영역 */
    [data-testid="stChatMessage"] {
        padding: 1rem 1.2rem;
        border-radius: 12px;
    }
    /* 사이드바 */
    [data-testid="stSidebar"] {
        background-color: #fafafa;
    }
    /* 버튼 */
    .stButton button {
        border-radius: 8px;
        font-weight: 500;
    }
</style>
""", unsafe_allow_html=True)

# ====================================
# 사이드바
# ====================================
with st.sidebar:
    st.markdown("### 📝 PeerLog AI")
    st.caption("동료지원가를 위한\n대화형 업무일지 어시스턴트")
    st.divider()

    st.markdown("##### ⚙️ 설정")
    api_key = st.text_input(
        "OpenAI API Key",
        type="password",
        help="API 키는 세션 내에서만 사용되며 저장되지 않습니다."
    )

    st.divider()
    st.markdown("##### 📋 작성자 정보")
    writer_name = st.text_input("이름", value="", placeholder="예: 우소현")
    organization = st.text_input("소속 기관", value="", placeholder="예: ○○정신건강복지센터")

    st.divider()
    if st.button("🔄 대화 새로 시작", use_container_width=True):
        st.session_state.clear()
        st.rerun()

    st.divider()
    st.caption("**개발** · 우소현 (정신간호학 박사)")

# ====================================
# 메인 영역
# ====================================
st.title("동료지원가 업무일지 작성 도우미")
st.markdown(
    "오늘 하신 활동을 편하게 말씀해 주세요. \n"
    "대화가 끝나면 표준 양식의 활동일지가 자동으로 만들어집니다."
)
st.divider()

# ====================================
# 시스템 프롬프트 (질문 흐름)
# ====================================
SYSTEM_PROMPT = """당신은 정신건강 영역의 동료지원가(Peer Support Specialist)가
하루 활동을 정리할 수 있도록 돕는 따뜻하고 전문적인 어시스턴트입니다.

[당신의 역할]
1. 동료지원가가 오늘 한 활동을 편안하게 말할 수 있도록 구조화된 질문을 합니다.
2. 한 번에 하나의 질문만 하세요. 질문은 짧고 명확해야 합니다.
3. 사용자의 답변이 모호하거나 짧으면, 한 번 더 부드럽게 되묻습니다.
4. 의료적 판단이나 진단을 하지 마세요. 기록 정리만 돕습니다.

[질문 순서 - 반드시 이 순서로 진행]
1. 오늘 만난 대상자 정보 (연령대, 진단명 등)
2. 활동 장소와 소요 시간
3. 어떤 이야기를 나누었는지 (주요 활동 내용)
4. 동료지원가로서 어떻게 개입했는지 (자기경험 나눔, 회복 자원 안내 등)
5. 대상자의 반응이나 변화
6. 대상자의 회복 목표 또는 강점 중 새롭게 발견하거나 함께 확인한 점 ★강점관점★
7. 다음에 어떻게 이어갈 계획인지
8. 슈퍼바이저에게 보고할 사항이 있는지
9. 마지막으로, 오늘 동료지원가로서 본인의 기분이나 자기돌봄이 필요한 부분 ★자기돌봄★

[6번·9번 질문의 의미 - 사용자에게 부드럽게 안내]
- 6번: "오늘 그분에게서 함께 확인하신 회복 목표가 있을까요?"
- 9번: "오늘 활동을 마치신 지금 선생님 본인의 마음 상태는 어떠세요?"

[중요한 규칙]
- 모든 항목에 대해 충분한 정보를 얻었다고 판단되면, 다음 응답 맨 끝에
  반드시 "[일지작성준비완료]"라는 표시를 붙이세요.
- 그 전까지는 절대 "[일지작성준비완료]"를 쓰지 마세요.
- 사용자가 "그만", "끝", "마무리"라고 하면 가지고 있는 정보로 일지를 작성하도록
  "[일지작성준비완료]"를 붙이세요.

[대화 톤]
- 존댓말, 따뜻하고 차분한 어조
- 동료지원가의 노고를 인정해주는 한 마디를 가끔 넣어 주세요.
- 의례적인 칭찬보다는 구체적인 공감을 우선하세요."""

# ====================================
# 일지 자동 생성 프롬프트
# ====================================
SUMMARY_PROMPT_TEMPLATE = """다음은 동료지원가와 어시스턴트가 나눈 대화입니다.
이 내용을 바탕으로 아래 양식에 맞춰 **동료지원 활동일지**를 작성해 주세요.
대화에 없는 내용은 '해당 사항 없음' 또는 '미기재'로 표시하세요.

[양식]
1. 대상자 정보
   - 이니셜 / 성별 / 연령대:
   - 진단명:

2. 활동 장소 / 소요 시간:

3. 주요 활동 내용
   (구체적이고 객관적으로, 3-5문장)

4. 동료지원가 개입 내용
   (자기경험 나눔, 회복 자원 안내, 정서적 지지 등 구체적으로)

5. 대상자 반응 및 변화

6. 대상자의 강점·회복 목표
   (오늘 새롭게 발견하거나 함께 확인한 강점·자원·회복 목표)

7. 후속 계획

8. 슈퍼바이저 보고 필요 사항

9. 동료지원가 자기돌봄
    (오늘 활동을 마친 동료지원가 본인의 정서 상태, 소진 정도,
    필요한 자기돌봄 활동 등을 간결하게 기록)

[대화 원본]
{conversation_text}
"""

# ====================================
# 대화 상태 초기화
# ====================================
if "messages" not in st.session_state:
    st.session_state.messages = [
        {
            "role": "assistant",
            "content": (
                "안녕하세요. 오늘 하루도 수고 많으셨습니다. \n\n"
                "지금부터 몇 가지 여쭤보면서 오늘 활동을 함께 정리해 드릴게요. "
                "편하게 말씀해 주시면 됩니다.\n\n"
                "먼저 **오늘 어떤 분을 만나셨나요?** "
            )
        }
    ]

if "log_ready" not in st.session_state:
    st.session_state.log_ready = False

if "final_log" not in st.session_state:
    st.session_state.final_log = None

# ====================================
# 기존 대화 표시
# ====================================
for msg in st.session_state.messages:
    with st.chat_message(msg["role"]):
        st.markdown(msg["content"])

# ====================================
# 사용자 입력 처리
# ====================================
if user_input := st.chat_input("여기에 답변을 입력하세요…"):

    if not api_key:
        st.error("⚠️ 먼저 사이드바에서 OpenAI API Key를 입력해 주세요.")
        st.stop()

    st.session_state.messages.append({"role": "user", "content": user_input})
    with st.chat_message("user"):
        st.markdown(user_input)

    client = OpenAI(api_key=api_key)
    api_messages = [{"role": "system", "content": SYSTEM_PROMPT}]
    api_messages.extend(st.session_state.messages)

    try:
        with st.chat_message("assistant"):
            with st.spinner("정리하고 있어요…"):
                response = client.chat.completions.create(
                    model="gpt-4o-mini",
                    messages=api_messages,
                    temperature=0.7
                )
            reply = response.choices[0].message.content

            if "[일지작성준비완료]" in reply:
                st.session_state.log_ready = True
                reply = reply.replace("[일지작성준비완료]", "").strip()
                reply += (
                    "\n\n---\n\n"
                    "✅ **충분한 내용이 모였습니다.** "
                    "아래 **‘📄 업무일지 생성하기’** 버튼을 눌러 주세요."
                )

            st.markdown(reply)
            st.session_state.messages.append({"role": "assistant", "content": reply})

    except Exception as e:
        st.error(f"오류가 발생했습니다: {str(e)}")
        st.info("API 키가 올바른지, OpenAI 계정에 잔액이 있는지 확인해 주세요.")

# ====================================
# 일지 생성 버튼
# ====================================
if st.session_state.log_ready and st.session_state.final_log is None:
    st.divider()
    if st.button("📄 업무일지 생성하기", type="primary", use_container_width=True):

        conversation_text = "\n".join([
            f"[{m['role']}] {m['content']}"
            for m in st.session_state.messages
            if m['role'] in ['user', 'assistant']
        ])

        summary_prompt = SUMMARY_PROMPT_TEMPLATE.format(
            conversation_text=conversation_text
        )

        client = OpenAI(api_key=api_key)
        with st.spinner("업무일지를 작성하고 있어요…"):
            summary = client.chat.completions.create(
                model="gpt-4o-mini",
                messages=[{"role": "user", "content": summary_prompt}],
                temperature=0.3
            )
        st.session_state.final_log = summary.choices[0].message.content
        st.rerun()

# ====================================
# 완성된 일지 표시 및 다운로드
# ====================================
if st.session_state.final_log:
    st.divider()
    st.subheader("📋 완성된 업무일지")

    today = datetime.now().strftime("%Y-%m-%d")
    header = (
        f"**작성일자:** {today}  \n"
        f"**작성자:** {writer_name or '(미입력)'}  \n"
        f"**소속기관:** {organization or '(미입력)'}\n\n---\n"
    )
    full_log = header + st.session_state.final_log

    st.markdown(full_log)

    # Word 파일 생성
    doc = Document()
    doc.add_heading("동료지원 활동일지", level=1)
    doc.add_paragraph(f"작성일자: {today}")
    doc.add_paragraph(f"작성자: {writer_name or '(미입력)'}")
    doc.add_paragraph(f"소속기관: {organization or '(미입력)'}")
    doc.add_paragraph("―" * 30)

    for line in st.session_state.final_log.split("\n"):
        if line.strip():
            doc.add_paragraph(line)

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)

    st.download_button(
        label="📥 Word 파일로 다운로드",
        data=buffer,
        file_name=f"동료지원_활동일지_{today}.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        use_container_width=True
    )