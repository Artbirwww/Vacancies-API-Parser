import requests
import pandas as pd
import time
from datetime import datetime

BASE_URL = "http://opendata.trudvsem.ru/api/v1/vacancies"
RESULT_FILE = f"vacancies_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
TIMEOUT = 60
PAGE_LIMIT = 100
MAX_RECORDS = 10000

# not_state = [
#     "буровзрывник", "врывник на разрез", 
#     "взрывотехник на разрез","взрывник в карьере", "взрывник разреза",
#     "оператор буровой установки", "заряжальщик скважин", "маркшейдер-взрывник",
#     "взрывник-маркшейдер",
#     "инженер БВР", "техник БВР",  "производитель взрывных работ",
#     "спасатель разрез", "спасатель карьер", "оператор белаз",
#     "взрывотехник",
#     "взрывотехник разреза", "взрывотехник карьера", "взрывопромышленник",
#     "работник ВГСЧ", "боец ВГСЧ", "командир взвода ВГСЧ",
#     "начальник ВГСЧ", "диспетчер ВГСЧ", "оператор БелАЗа", 
#     "оператор белаза", "оператор самосвала БелАЗ",
#     "бульдозерист карьера", "бульдозерист разреза",
#     "оператор бульдозера", 
#     "экскаваторщик карьер", "экскаваторщик разрез", "оператор экскаватора в карьере",
#     "экскаваторщик на горной добыче", "экскаваторщик ЭКГ",
# ]

SEARCH_QUERIES = [
    # Горный инженер
    "горный инженер", "инженер горных работ", "главный инженер разреза",
    "горный мастер", "мастер горный", "горный техник", "техник горных работ",
    "инженер карьера", "инженер разреза", "главный инженер карьера",
    "горный инженер-технолог", 
    
    # Взрывные работы
    "горный взрывник", "мастер взрывных работ", 
    "горный инженер-взрывник", "горный техник-взрывник", "взрывник на открытых работах", "мастер буровзрывных работ",
    "взрывник", 
    "инженер-взрывник", "техник-взрывник",
    "буровой мастер", "мастер буровых работ",
    "машинист буровой установки",
    "подрывник",
    "маркшейдер взрывных работ", "мастер БВР", 
    "специалист взрывных работ", 
    
    # Спасатель
    "горный спасатель", 
    "командир горноспасательного отделения",
    "горноспасатель", "спасатель на горных работах",
    
    # Техника: Белазы
    "машинист белаз", "водитель белаз",  "водитель карьерный самосвал",
    "оператор карьерного самосвала", "водитель карьерного самосвала", "машинист карьерного самосвала",
    "машинист БелАЗа", "водитель БелАЗа", "водитель белаза",
    "машинист белаза", "водитель карьерного самосвала БелАЗ",
    "машинист карьерного самосвала БелАЗ", "водитель самосвала БелАЗ",
    "машинист самосвала БелАЗ", 
    "водитель карьерной техники", "машинист карьерной техники",
    "водитель автосамосвала", "машинист автосамосвала", "оператор автосамосвала",
    
    # Техника: Бульдозеры
    "машинист бульдозер", "машинист бульдозера", "бульдозерист", "водитель бульдозера",
    "машинист бульдозера на карьер", "машинист бульдозера на разрез",
    "водитель бульдозера в карьере", "машинист бульдозера в карьере",
    "тракторист-бульдозерист", "машинист бульдозера 6 разряда", "машинист бульдозера 5 разряда",
    "бульдозерист на горных работах",
    
    # Техника: Экскаваторы
    "машинист экскаватора", "экскаваторщик", "оператор экскаватора",
    "машинист экскаватора на карьер", "машинист экскаватора на разрез",
    "машинист гидравлического экскаватора", "машинист карьерного экскаватора",
    "машинист экскаватора ЭКГ", "машинист ЭКГ",
    "машинист экскаватора 8 разряда", "машинист экскаватора 7 разряда",
    "машинист экскаватора 6 разряда",
]

def get_all_vacancies(search_text):
    all_vacancies = []
    offset = 0
    
    while offset < MAX_RECORDS:
        params = {"text": search_text, "offset": offset, "limit": PAGE_LIMIT}
        try:
            response = requests.get(BASE_URL, params=params, timeout=TIMEOUT)
            response.raise_for_status()
            data = response.json()
            
            if data.get("status") != "200":
                break
                
            results = data.get("results", {}).get("vacancies", [])
            if not results:
                break
                
            all_vacancies.extend(results)
            total = data.get("meta", {}).get("total", 0)
            print(f"  {search_text}: Загружено {len(all_vacancies)} из --- {total}")
            
            if len(results) < PAGE_LIMIT or offset + PAGE_LIMIT >= total:
                break
            offset += PAGE_LIMIT
            time.sleep(0.5)
            
        except Exception as error:
            print(f"  Ошибка: {error}")
            break
    return all_vacancies

def parse_vacancy(vacancy_data, query):
    if not vacancy_data or "vacancy" not in vacancy_data:
        return None
    v = vacancy_data["vacancy"]
    company = v.get("company", {})
    region = v.get("region", {})
    category = v.get("category", {})
    requirement = v.get("requirement", {})
    address = v.get("addresses", {}).get("address", [{}])[0]
    work_place = v.get("workPlaceType", {})
    contacts = v.get("contact_list", [])
    phone = next((c["contact_value"] for c in contacts if c["contact_type"] == "Телефон"), "")
    email = next((c["contact_value"] for c in contacts if c["contact_type"] == "Эл. почта"), "")
    
    return {
        "Position": v.get("job-name"),
        # "Typical_position": v.get("typicalPosition"),
        # "Profession_code": v.get("code_profession"),
        "Salary": v.get("salary"),
        "Salary_min": v.get("salary_min"),
        "Salary_max": v.get("salary_max"),
        "Currency": v.get("currency"),
        # "Employment": v.get("employment"),
        # "Schedule": v.get("schedule"),
        # "Qualification": v.get("qualification"),
        # "Requirements": v.get("requirements"),
        "Duties": v.get("duty"),
        "Experience_years": requirement.get("experience"),
        "Education": requirement.get("education"),
        "Specialization": category.get("specialisation"),
        "Region": region.get("name"),
        # "Region_code": region.get("region_code"),
        "Address": address.get("location"),
        "Latitude": address.get("lat"),
        "Longitude": address.get("lng"),
        "Employer": company.get("name"),
        # "INN": company.get("inn"),
        # "KPP": company.get("kpp"),
        # "OGRN": company.get("ogrn"),
        # "Employer_code": company.get("companycode"),
        "Employer_website": company.get("url"),
        "Employer_email": company.get("email"),
        "Contact_person": v.get("contact_person"),
        "Phone": phone,
        "Email": email,
        "Work_places": v.get("work_places"),
        # "Social_protected": v.get("social_protected"),
        "Work_place_ordinary": work_place.get("workPlaceOrdinary"), 
        "Work_place_quota": work_place.get("workPlaceQuota"),
        "Work_place_special": work_place.get("workPlaceSpecial"), 
        "Work_place_foreign": work_place.get("workPlaceForeign"),
        # "Skills": "; ".join(v.get("skills", [])),
        # "Conditions": v.get("conditions"),
        # "Medical_documents": v.get("medicalDocuments"),
        # "Training_days": v.get("trainingDays"),
        "Source": v.get("source"),
        # "URL": v.get("vac_url"),
        "Search_query": query
    }

def main():
    all_data = []
    for query in SEARCH_QUERIES:
        print(f"Парсинг: {query}")
        vacancies = get_all_vacancies(query)
        for item in vacancies:
            parsed = parse_vacancy(item, query)
            if parsed:
                all_data.append(parsed)
        time.sleep(1)
    
    if all_data:
        df = pd.DataFrame(all_data)
        df.to_excel(RESULT_FILE, index=False, engine="openpyxl")
        print(f"Готово! Сохранено {len(df)} записей в {RESULT_FILE}")
    else:
        print("Нет вакансий")

if __name__ == "__main__":
    main()