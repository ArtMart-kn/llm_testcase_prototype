from __future__ import annotations
import io, json, os, re, time
from pathlib import Path
import pandas as pd
import streamlit as st
from dotenv import load_dotenv
from docx import Document
from core.generator import generate_test_cases
from core.schemas import TestCase
from core.exporters import to_csv_bytes, to_gherkin, to_docx_bytes, to_xlsx_bytes
from evaluation.metrics import requirement_coverage, duplicate_candidates, extract_requirement_ids

load_dotenv()
st.set_page_config(page_title="Генератор тест-кейсів", page_icon="🧪", layout="wide")

DEFAULT_SPEC = '''# Специфікація вебсайту «Цифрова кафедра»
URL: https://dep-web-gamma.vercel.app/

## Призначення
Вебсайт представляє цифрову кафедру, її команду, проєкти, діяльність та контактну інформацію. Користувач переглядає розділи сайту, шукає учасників команди й проєкти, фільтрує події та надсилає повідомлення через контактну форму.

## Функціональні вимоги
REQ-01. Навігаційне меню: пункти «Команда», «Проєкти», «Діяльність» і «Контакти» відкривають відповідні розділи сайту.
REQ-02. Пошук учасників команди: на сторінці «Команда» користувач може шукати учасників за ім’ям або прізвищем. За відсутності збігів відображається порожній результат або повідомлення.
REQ-03. Пошук проєктів: на сторінці «Проєкти» доступний пошук за назвою або її частиною. За відсутності збігів відображається порожній результат або повідомлення.
REQ-04. Фільтрація подій: на сторінці «Діяльність» доступні фільтри подій. Список оновлюється за вибраними критеріями; скидання фільтрів повертає всі доступні події.
REQ-05. Обов’язкові поля контактної форми: форма не надсилається, якщо обов’язкові поля не заповнені; для таких полів показується валідація.
REQ-06. Формат електронної пошти: некоректна адреса, наприклад «test123», не дозволяє надіслати форму; користувач отримує повідомлення про помилку.
REQ-07. Згода на обробку персональних даних: без встановленого прапорця згоди форма не надсилається. Після надання згоди надсилання можливе за умови коректності інших даних.
REQ-08. Коректність електронної пошти: адреса «a@» визначається як некоректна; після заміни на «test@example.com» помилка валідації зникає.

## Примітки для тестування
Перевіряти позитивні та негативні сценарії, не вигадувати поведінку, якої немає у вимогах. Для кожного тест-кейсу вказувати ID вимоги, передумови, кроки, тестові дані та однозначний очікуваний результат.
'''

if "spec_text" not in st.session_state:
    st.session_state.spec_text = DEFAULT_SPEC
if "test_cases" not in st.session_state:
    st.session_state.test_cases = []
if "generation_meta" not in st.session_state:
    st.session_state.generation_meta = None
if "raw_response" not in st.session_state:
    st.session_state.raw_response = ""


def read_uploaded(file) -> str:
    suffix = Path(file.name).suffix.lower()
    raw = file.getvalue()
    if suffix == ".docx":
        doc = Document(io.BytesIO(raw))
        chunks = [p.text for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                cells = [c.text.strip().replace("\n", " ") for c in row.cells]
                if any(cells): chunks.append(" | ".join(cells))
        return "\n".join(chunks)
    if suffix == ".pdf":
        try:
            import pypdf
            reader = pypdf.PdfReader(io.BytesIO(raw))
            return "\n".join(page.extract_text() or "" for page in reader.pages)
        except Exception as exc:
            raise ValueError(f"Не вдалося прочитати PDF: {exc}")
    return raw.decode("utf-8-sig", errors="replace")


def dataframe_cases(cases):
    return pd.DataFrame([{
        "ID": c.id, "ID вимоги": c.requirement_id, "Назва": c.title,
        "Передумови": c.preconditions, "Кроки виконання": "\n".join(c.steps),
        "Тестові дані": c.test_data, "Очікуваний результат": c.expected_result,
        "Пріоритет": c.priority, "Тип тестування": c.test_type,
        "Фактичний результат": c.actual_result, "Статус": c.status
    } for c in cases])


def parse_editor(df):
    cases = []
    for i, row in df.fillna("").iterrows():
        steps = [x.strip() for x in str(row.get("Кроки виконання", "")).splitlines() if x.strip()]
        if not str(row.get("Назва", "")).strip():
            continue
        cases.append(TestCase(
            id=str(row.get("ID", f"TC-{i+1:03d}")),
            requirement_id=str(row.get("ID вимоги", "UNSPECIFIED")) or "UNSPECIFIED",
            title=str(row.get("Назва", "")), preconditions=str(row.get("Передумови", "")),
            steps=steps or ["Виконати перевірку відповідно до назви тест-кейсу"],
            test_data=str(row.get("Тестові дані", "")),
            expected_result=str(row.get("Очікуваний результат", "")) or "Очікувана поведінка відповідає специфікації.",
            priority=str(row.get("Пріоритет", "Medium")) if str(row.get("Пріоритет", "Medium")) in ["High","Medium","Low"] else "Medium",
            test_type=str(row.get("Тип тестування", "Other")) if str(row.get("Тип тестування", "Other")) in ["Positive","Negative","Boundary","Other"] else "Other",
            actual_result=str(row.get("Фактичний результат", "")),
            status=str(row.get("Статус", "Not Run")) if str(row.get("Статус", "Not Run")) in ["Passed","Failed","Blocked","Not Run"] else "Not Run"
        ))
    return cases

st.title("🧪 Генератор тест-кейсів на основі великих мовних моделей")
st.caption("Специфікація сайту редагується користувачем. На її основі система формує, перевіряє, редагує та експортує тест-кейси.")

with st.sidebar:
    st.header("Налаштування генерації")
    provider = st.selectbox("Провайдер моделі", ["Ollama (локальна модель)", "Anthropic Claude API", "Google Gemini API"])
    if provider.startswith("Ollama"):
        model = st.text_input("Назва моделі", os.getenv("OLLAMA_MODEL", "qwen3.8:latest"))
        base_url = st.text_input("Адреса Ollama", os.getenv("OLLAMA_BASE_URL", "http://localhost:11434"))
    elif provider.startswith("Anthropic"):
        model = st.text_input("Модель Claude", os.getenv("ANTHROPIC_MODEL", "claude-3-5-haiku-latest")); base_url = ""
    else:
        model = st.text_input("Модель Gemini", os.getenv("GEMINI_MODEL", "gemini-3.5-flash-lite")); base_url = ""
    strategy = st.selectbox("Стратегія промптингу", ["Zero-shot", "Few-shot", "Structured prompt", "Two-stage"])
    temperature = st.slider("Temperature", 0.0, 1.0, 0.2, 0.1)
    max_cases = st.slider("Максимальна кількість тест-кейсів", 1, 50, 12)
    st.divider()
    st.caption("Ключі API задаються у файлі .env. Для локального режиму має бути запущена Ollama.")

# App workflow tabs
spec_tab, gen_tab, cases_tab, eval_tab = st.tabs(["1. Специфікація", "2. Генерація", "3. Тест-кейси", "4. Аналіз та оцінювання"])

with spec_tab:
    st.subheader("Специфікація програмного забезпечення")
    st.markdown("Специфікація не прив’язана до одного сайту. Її можна повністю замінити, відредагувати або завантажити з документа.")
    uploaded_spec = st.file_uploader("Завантажити специфікацію (DOCX, PDF, TXT, MD)", type=["docx", "pdf", "txt", "md"], key="spec_upload")
    c1, c2 = st.columns([1, 1])
    with c1:
        if st.button("Імпортувати завантажений документ", use_container_width=True, disabled=uploaded_spec is None):
            try:
                st.session_state.spec_text = read_uploaded(uploaded_spec)
                st.success("Специфікацію імпортовано. Перевірте та за потреби відредагуйте текст нижче.")
                st.rerun()
            except Exception as e: st.error(str(e))
    with c2:
        if st.button("Відновити приклад для «Цифрової кафедри»", use_container_width=True):
            st.session_state.spec_text = DEFAULT_SPEC
            st.rerun()
    st.text_area("Текст специфікації", key="spec_text", height=440,
                 help="Вкажіть призначення системи, URL (за наявності), функціональні та нефункціональні вимоги. Рекомендовано присвоїти вимогам ID: REQ-01, REQ-02 тощо.")
    ids = extract_requirement_ids(st.session_state.spec_text)
    st.info(f"Виявлено ідентифікаторів вимог: {len(ids)}" + (f" — {', '.join(ids)}" if ids else ". Додайте ID, наприклад REQ-01, щоб рахувати покриття вимог."))
    st.download_button("Зберегти поточну специфікацію (.txt)", st.session_state.spec_text.encode("utf-8"), "software_specification.txt", "text/plain", use_container_width=True)

with gen_tab:
    st.subheader("Генерація тест-кейсів")
    if not st.session_state.spec_text.strip(): st.warning("Спочатку додайте специфікацію на вкладці «Специфікація».")
    st.write(f"**Поточна специфікація:** {len(st.session_state.spec_text)} символів · **Вимог з ID:** {len(extract_requirement_ids(st.session_state.spec_text))}")
    st.markdown("Стратегія **Two-stage** виконує два окремі звернення до моделі: аналіз вимог, потім побудова тест-кейсів на основі аналізу.")
    if st.button("Згенерувати тест-кейси", type="primary", use_container_width=True):
        if not st.session_state.spec_text.strip(): st.error("Специфікація порожня.")
        else:
            try:
                with st.spinner("Виконується генерація тест-кейсів..."):
                    result = generate_test_cases(st.session_state.spec_text, provider, model, strategy, temperature, max_cases, base_url)
                st.session_state.test_cases = result.test_cases
                st.session_state.raw_response = result.raw_response
                st.session_state.generation_meta = {"provider": provider, "model": model, "strategy": strategy,
                    "temperature": temperature, "generation_time_seconds": result.generation_time_seconds,
                    "specification_snapshot": st.session_state.spec_text}
                st.success(f"Створено {len(result.test_cases)} тест-кейсів за {result.generation_time_seconds:.2f} с. Перейдіть на вкладку «Тест-кейси».")
            except Exception as e:
                st.error(f"Помилка генерації: {e}")
                st.info("Перевірте доступність моделі, назву моделі та API-ключ у .env.")
    if st.session_state.generation_meta:
        m = st.session_state.generation_meta
        st.caption(f"Остання генерація: {m['provider']} · {m['model']} · {m['strategy']} · {m['generation_time_seconds']:.2f} с")

with cases_tab:
    st.subheader("Перегляд і редагування тест-кейсів")
    st.markdown("Можна редагувати комірки таблиці, додавати та видаляти рядки. Після натискання кнопки зміни зберігаються в поточному сеансі.")
    import_file = st.file_uploader("Імпортувати готові тест-кейси (DOCX або JSON)", type=["docx", "json"], key="cases_upload")
    if import_file is not None and st.button("Завантажити тест-кейси з файлу"):
        try:
            if import_file.name.lower().endswith(".json"):
                payload = json.loads(import_file.getvalue().decode("utf-8"))
                rows = payload.get("test_cases", payload) if isinstance(payload, dict) else payload
                st.session_state.test_cases = [TestCase.model_validate(x) for x in rows]
            else:
                text_doc = read_uploaded(import_file)
                st.session_state.imported_cases_text = text_doc
                st.warning("Текст DOCX зчитано. Для точного імпорту таблиць тест-кейсів рекомендується JSON; DOCX зберігається як текст специфікації.")
            st.rerun()
        except Exception as e: st.error(f"Не вдалося імпортувати: {e}")
    if st.session_state.test_cases:
        df = dataframe_cases(st.session_state.test_cases)
        edited = st.data_editor(df, use_container_width=True, hide_index=True, num_rows="dynamic", height=520,
            column_config={"Кроки виконання": st.column_config.TextColumn(width="large"), "Очікуваний результат": st.column_config.TextColumn(width="large"), "Статус": st.column_config.SelectboxColumn(options=["Not Run","Passed","Failed","Blocked"]), "Пріоритет": st.column_config.SelectboxColumn(options=["High","Medium","Low"]), "Тип тестування": st.column_config.SelectboxColumn(options=["Positive","Negative","Boundary","Other"])})
        if st.button("Зберегти зміни в тест-кейсах", type="primary"):
            try:
                st.session_state.test_cases = parse_editor(edited)
                st.success("Зміни збережено."); st.rerun()
            except Exception as e: st.error(f"Помилка структури тест-кейсу: {e}")
        current = dataframe_cases(st.session_state.test_cases)
        st.divider(); st.markdown("**Експорт результатів**")
        ec1, ec2, ec3, ec4 = st.columns(4)
        with ec1: st.download_button("CSV", to_csv_bytes(current), "test_cases.csv", "text/csv", use_container_width=True)
        with ec2: st.download_button("Excel", to_xlsx_bytes(current), "test_cases.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
        with ec3: st.download_button("Word", to_docx_bytes(st.session_state.test_cases), "test_cases.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)
        with ec4: st.download_button("Gherkin", to_gherkin(st.session_state.test_cases).encode("utf-8"), "test_cases.feature", "text/plain", use_container_width=True)
        st.download_button("JSON (структуровані дані)", json.dumps({"test_cases": [c.model_dump() for c in st.session_state.test_cases]}, ensure_ascii=False, indent=2).encode("utf-8"), "test_cases.json", "application/json")
    else:
        st.info("Тест-кейсів поки немає. Згенеруйте їх на вкладці «Генерація» або імпортуйте JSON.")

with eval_tab:
    st.subheader("Автоматичний аналіз")
    if st.session_state.test_cases:
        cases = st.session_state.test_cases
        req_ids = extract_requirement_ids(st.session_state.spec_text)
        coverage = requirement_coverage(req_ids, cases)
        a,b,c,d = st.columns(4)
        a.metric("Кількість тест-кейсів", len(cases))
        b.metric("Покриття вимог", f"{coverage['coverage']:.1%}" if coverage["total"] else "Н/Д")
        c.metric("Вимог у специфікації", coverage["total"])
        d.metric("Без покриття", len(coverage["uncovered"]))
        if coverage["uncovered"]: st.warning("Вимоги без прив’язаних тест-кейсів: " + ", ".join(coverage["uncovered"]))
        dups = duplicate_candidates(cases)
        st.markdown("**Потенційні дублікати** (лексична схожість; результат потребує ручної перевірки).")
        st.dataframe(pd.DataFrame(dups) if dups else pd.DataFrame(columns=["Тест-кейс 1","Тест-кейс 2","Схожість"]), use_container_width=True, hide_index=True)
        st.divider(); st.subheader("Експертне оцінювання")
        with st.form("expert_eval"):
            expert = st.text_input("Код експерта", "E1")
            correctness = st.slider("Коректність", 1, 5, 3)
            completeness = st.slider("Повнота", 1, 5, 3)
            executability = st.slider("Виконуваність", 1, 5, 3)
            unsupported = st.number_input("Кількість непідтверджених припущень", 0, 100, 0)
            notes = st.text_area("Коментар")
            submitted = st.form_submit_button("Зберегти оцінку")
        if submitted:
            Path("data").mkdir(exist_ok=True)
            record = {"expert": expert, "correctness": correctness, "completeness": completeness,
                      "executability": executability, "unsupported_assumptions": unsupported, "notes": notes,
                      "generation": st.session_state.generation_meta}
            with open("data/expert_evaluations.jsonl", "a", encoding="utf-8") as f: f.write(json.dumps(record, ensure_ascii=False) + "\n")
            st.success("Оцінку збережено в data/expert_evaluations.jsonl")
    else: st.info("Спочатку згенеруйте або імпортуйте тест-кейси.")
    if st.session_state.raw_response:
        with st.expander("Переглянути первинну відповідь моделі"): st.code(st.session_state.raw_response, language="json")

st.divider()
st.caption("Дані зберігаються в межах поточного сеансу Streamlit; експортовані файли можна зберігати локально. Автоматичні метрики не замінюють експертну перевірку якості тест-кейсів.")
