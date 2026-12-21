#!/usr/bin/env python3
import requests
import json
import csv
import os
import time
import threading
import uuid
from concurrent.futures import ThreadPoolExecutor, as_completed
from dotenv import load_dotenv
from pypinyin import lazy_pinyin, Style

# 加载环境变量（使用脚本所在目录的.env文件）
script_dir = os.path.dirname(os.path.abspath(__file__))
load_dotenv(os.path.join(script_dir, '.env'))

APP_ID = os.getenv("FEISHU_APP_ID")
APP_SECRET = os.getenv("FEISHU_APP_SECRET")
FEISHU_COMPANY_NAME = os.getenv("FEISHU_COMPANY_NAME", "公司")  # 默认值为"公司"

# 配置重试
MAX_RETRIES = 3
RETRY_DELAY = 5  # 秒

# 姓氏多音字映射（作为姓氏时的正确读音）
SURNAME_PINYIN = {
    '曾': 'zeng',
    '卜': 'bu',
    '区': 'ou',
    '查': 'zha',
    '单': 'shan',
    '朴': 'piao',
    '仇': 'qiu',
    '黑': 'he',
    '盖': 'ge',
    '种': 'chong',
    '繁': 'po',
    '召': 'shao',
}

def name_to_pinyin(name):
    """将中文姓名转换为拼音（名.姓格式）"""
    if not name:
        return ""
    
    # 先替换多音字为姓氏读音
    for char, pinyin in SURNAME_PINYIN.items():
        name = name.replace(char, f'[{pinyin}]')
    
    # 转换为拼音
    pinyin_list = lazy_pinyin(name, style=Style.NORMAL)
    
    # 还原替换的拼音
    pinyin_list = [p.strip('[]') for p in pinyin_list]
    
    if len(pinyin_list) == 0:
        return ""
    elif len(pinyin_list) == 1:
        return pinyin_list[0].lower()
    else:
        # 姓是第一个字，名是后面的字
        surname = pinyin_list[0].lower()
        given_name = "".join(pinyin_list[1:]).lower()
        return f"{given_name}.{surname}"

def generate_uuid_from_email(email):
    """根据邮箱生成固定的 UUID"""
    if not email:
        return ""
    return str(uuid.uuid5(uuid.NAMESPACE_DNS, email.lower()))

def request_with_retry(method, url, **kwargs):
    """带重试的请求"""
    for i in range(MAX_RETRIES):
        try:
            if method == "GET":
                response = requests.get(url, timeout=30, **kwargs)
            else:
                response = requests.post(url, timeout=30, **kwargs)
            return response
        except (requests.exceptions.ConnectionError, 
                requests.exceptions.Timeout) as e:
            if i < MAX_RETRIES - 1:
                print(f"请求失败，{RETRY_DELAY}秒后重试... ({i+1}/{MAX_RETRIES})")
                time.sleep(RETRY_DELAY)
            else:
                print(f"请求失败，已重试{MAX_RETRIES}次: {e}")
                raise

def get_tenant_access_token():
    """获取 tenant_access_token"""
    url = "https://open.feishu.cn/open-apis/auth/v3/tenant_access_token/internal"
    headers = {"Content-Type": "application/json"}
    data = {"app_id": APP_ID, "app_secret": APP_SECRET}
    response = request_with_retry("POST", url, headers=headers, json=data)
    return response.json()["tenant_access_token"]

def get_total_user_count(token):
    """获取企业总人数"""
    url = "https://open.feishu.cn/open-apis/contact/v3/departments/0"
    headers = {"Authorization": f"Bearer {token}"}
    params = {"department_id_type": "open_department_id"}
    
    data = request_with_retry("GET", url, headers=headers, params=params).json()
    if data.get("code") != 0:
        raise RuntimeError(f"获取企业总人数失败: code={data.get('code')}")
    count = data["data"]["department"].get("member_count")
    if type(count) is not int or count <= 0:
        raise RuntimeError("飞书企业总人数无效")
    return count


def paginated_items(token, url, params, *, body=None, retry_counter=None):
    """通讯录 GET 和组织架构 POST 使用不同的分页字段。"""
    headers = {"Authorization": f"Bearer {token}"}
    cursor = ""
    seen_tokens = set()
    while True:
        if body is None:
            query = {**params, "page_size": 50, "department_id_type": "open_department_id"}
            if cursor:
                query["page_token"] = cursor
            method, kwargs = "GET", {"params": query}
        else:
            page = {"page_size": 100, "page_token": cursor}
            method, kwargs = "POST", {"params": params, "json": {**body, "page_request": page}}

        for attempt in range(MAX_RETRIES):
            response = request_with_retry(method, url, headers=headers, **kwargs).json()
            code = response.get("code")
            if code == 0:
                break
            if code not in (99991400, 2200) or attempt == MAX_RETRIES - 1:
                if code == 99991672 and body is not None:
                    raise RuntimeError("请检查飞书应用的 directory:employee:list 权限")
                raise RuntimeError(f"飞书请求失败 {url}: code={code}, msg={response.get('msg')}")
            if retry_counter is not None:
                retry_counter["count"] += 1
            time.sleep(1)

        data = response["data"]
        if body is None:
            yield from data.get("items", [])
            page = data
        else:
            yield from data.get("employees", [])
            page = data["page_response"]
        if page["has_more"] is False:
            return
        cursor = page.get("page_token")
        if not cursor or cursor in seen_tokens:
            raise RuntimeError("通讯录分页标记缺失或重复")
        seen_tokens.add(cursor)


def get_users_by_department(token, department_id, retry_counter=None):
    """获取指定部门的用户"""
    url = "https://open.feishu.cn/open-apis/contact/v3/users/find_by_department"
    return list(paginated_items(token, url, {
        "department_id": department_id,
        "user_id_type": "user_id",
    }, retry_counter=retry_counter))


def get_all_users(token, dept_ids_list, sequential=False):
    """聚合所有部门的成员。顺序模式复用相同的去重和失败处理。"""
    dept_ids = ["0"] + dept_ids_list
    start_time = time.time()
    
    # 第一阶段：并发获取所有部门的用户数据
    all_dept_users = []  # 存储每个部门的用户列表
    processed_count = 0
    first_result = True
    
    print(f"\r正在从 {len(dept_ids_list)} 个部门获取用户（含根部门共 {len(dept_ids)} 个）... (启动中 0.0s)", end='', flush=True)
    stop_timer = threading.Event()
    retry_counter = {'count': 0}  # 限流重试计数
    
    def show_startup_time():
        while not stop_timer.is_set():
            elapsed = time.time() - start_time
            print(f"\r正在从 {len(dept_ids_list)} 个部门获取用户（含根部门共 {len(dept_ids)} 个）... (启动中 {elapsed:.1f}s)", end='', flush=True)
            time.sleep(0.1)
    
    timer_thread = threading.Thread(target=show_startup_time, daemon=True)
    timer_thread.start()
    
    with ThreadPoolExecutor(max_workers=1 if sequential else 20) as executor:
        future_to_dept = {executor.submit(get_users_by_department, token, dept_id, retry_counter): dept_id 
                         for dept_id in dept_ids}
        
        for future in as_completed(future_to_dept):
            if first_result:
                stop_timer.set()
                timer_thread.join(timeout=0.2)
                startup_time = time.time() - start_time
                print(f"\r正在从 {len(dept_ids_list)} 个部门获取用户（含根部门共 {len(dept_ids)} 个）... (启动完成 {startup_time:.2f}s)")
                first_result = False
            
            try:
                all_dept_users.append(future.result())
            except Exception as exc:
                raise RuntimeError(f"获取部门 {future_to_dept[future]} 的用户失败: {exc}") from exc
            processed_count += 1
            print(f"\r  进度: {processed_count}/{len(dept_ids)}", end='', flush=True)

    print()
    users_by_id = {}
    total_fetched = sum(map(len, all_dept_users))
    for users in all_dept_users:
        for user in users:
            uid = user.get("user_id")
            if not uid:
                raise RuntimeError("通讯录成员缺少 user_id")
            previous = users_by_id.setdefault(uid, user)
            if is_agent(previous) != is_agent(user):
                raise RuntimeError("同一用户的 AI 同事标记不一致")

    all_users = list(users_by_id.values())
    elapsed_time = time.time() - start_time
    duplicate_count = total_fetched - len(all_users)
    print(f"共获取 {len(all_users)} 个用户，耗时 {elapsed_time:.2f} 秒")
    if retry_counter['count'] > 0:
        print(f"  限流重试次数: {retry_counter['count']}")
    if duplicate_count > 0:
        print(f"  跨部门重复记录: {duplicate_count} 条")
    
    return all_users, total_fetched

def export_to_csv(users, dept_map):
    """导出到 CSV 文件"""
    # 获取项目根目录（脚本所在目录）
    script_dir = os.path.dirname(os.path.abspath(__file__))
    output_dir = os.path.join(script_dir, 'output')
    
    os.makedirs(output_dir, exist_ok=True)
    output_file = os.path.join(output_dir, 'feishu_users.csv')
    
    exported = 0
    
    with open(output_file, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(["user_id", "open_id", "union_id", "uuid", "name", "pinyin", "enterprise_email", "mobile", "employee_no", "employee_type", "job_title", "status", "dept_id", "dept_name", "department_ids", "department_names"])
        
        for user in users:
            if is_agent(user):
                continue
            # 排除冻结和离职用户
            status_obj = user.get("status", {})
            if isinstance(status_obj, dict):
                is_frozen = status_obj.get("is_frozen", False)
                is_resigned = status_obj.get("is_resigned", False)
                if is_frozen or is_resigned:
                    continue
            
            # 排除外包(3)、劳务(4)、顾问(5)
            if user.get("employee_type") in [3, 4, 5]:
                continue
            
            # 排除测试/功能性账号（名字含"账号"或"测试"字样）
            user_name = user.get("name", "")
            if "账号" in user_name or "测试" in user_name:
                print(f"⏭ 跳过测试/功能账号: {user_name} (工号: {user.get('employee_no', '')})")
                continue
            
            user_id = user.get("user_id", "")
            open_id = user.get("open_id", "")
            union_id = user.get("union_id", "")
            name = user.get("name", "")
            pinyin = name_to_pinyin(name)
            enterprise_email = user.get("enterprise_email", "")
            user_uuid = generate_uuid_from_email(enterprise_email)
            mobile = user.get("mobile", "")
            employee_no = user.get("employee_no", "")
            employee_type = user.get("employee_type", "")
            job_title = user.get("job_title", "")
            
            # 获取用户状态信息
            is_activated = status_obj.get("is_activated", "")
            is_frozen = status_obj.get("is_frozen", "")
            is_resigned = status_obj.get("is_resigned", "")
            status = f"激活:{is_activated}|冻结:{is_frozen}|离职:{is_resigned}"
            
            # 获取部门信息（用户可能属于多个部门）
            department_ids = user.get("department_ids", [])
            dept_id = department_ids[0] if department_ids else ""
            dept_name = user.get("department_name", "")
            
            # 记录所有部门
            all_dept_ids = ";".join(department_ids)
            all_dept_names = ";".join([dept_map.get(did, "") for did in department_ids])
            
            exported += 1
            writer.writerow([user_id, open_id, union_id, user_uuid, name, pinyin, enterprise_email, mobile, employee_no, employee_type, job_title, status, dept_id, dept_name, all_dept_ids, all_dept_names])
    
    print(f"已导出 {exported} 个用户到 {output_file}")


def is_agent(user):
    flag = user.get("is_agent", False)
    if type(flag) is not bool:
        raise RuntimeError("飞书返回了无效的 is_agent 标记")
    return flag


def list_departments(token, with_agents=False):
    url = "https://open.feishu.cn/open-apis/contact/v3/departments/0/children"
    result = {}
    for dept in paginated_items(token, url, {
        "fetch_child": "true",
        "with_agent_department": "true" if with_agents else "false",
    }):
        did = dept["open_department_id"]
        if not did or did == "0" or did in result:
            raise RuntimeError("部门 ID 无效或重复")
        result[did] = dept
    return result


def get_department_info(token):
    """从递归接口重建原 CSV 的层级，保留一级部门从 0 开始的约定。"""
    print("正在获取部门信息...")
    departments = list_departments(token)
    dept_map = {did: d["name"] for did, d in departments.items()}
    dept_list = []
    for did, dept in departments.items():
        parent = dept["parent_department_id"]
        ancestor = parent
        level = 0
        while ancestor != "0":
            if ancestor not in departments or level >= len(departments):
                raise RuntimeError("飞书部门层级不完整或存在循环")
            ancestor = departments[ancestor]["parent_department_id"]
            level += 1
        dept_list.append(dict(dept_id=did, dept_name=dept["name"],
                              parent_dept_id=parent, level=level))
    dept_list.sort(key=lambda d: d["level"])
    print(f"共获取 {len(dept_map)} 个部门")
    return dept_map, dept_list


def get_directory_identities(token, department_ids):
    """含内置部门和根部门，按应用内 open_id 去重，同一成员可属于多个部门。"""
    url = "https://open.feishu.cn/open-apis/directory/v1/employees/filter"
    params = {"employee_id_type": "open_id", "department_id_type": "open_department_id",
              "with_agent": "true"}
    ids = ["0", *department_ids]
    identities = {}
    for start in range(0, len(ids), 50):
        body = {
            "filter": {"conditions": [
                {"field": "work_info.staff_status", "operator": "eq", "value": "1"},
                {"field": "base_info.departments.department_id", "operator": "in",
                 "value": json.dumps(ids[start:start + 50])},
            ]},
            "required_fields": ["base_info.employee_id", "base_info.is_agent"],
        }
        for employee in paginated_items(token, url, params, body=body):
            info = employee["base_info"]
            oid, agent = info.get("employee_id"), info.get("is_agent")
            if not oid or type(agent) is not bool:
                raise RuntimeError("员工列表缺少有效的 open_id 或 is_agent")
            if identities.setdefault(oid, agent) != agent:
                raise RuntimeError("员工列表中同一账号的 AI 同事标记不一致")
    return identities


def validate_users(users, identities, total):
    """先校验含 AI 的全量账号，再逐一核对真人名单，最后才应用导出规则。"""
    expected = {oid for oid, agent in identities.items() if not agent}
    print(f"企业总人数(飞书): {total}，员工列表去重: {len(identities)}，"
          f"真人成员: {len(expected)}，AI 同事: {len(identities) - len(expected)}")
    if len(identities) != total or not expected:
        raise RuntimeError("员工列表与飞书总人数不一致或没有真人成员")

    humans = []
    actual = set()
    for user in users:
        oid = user.get("open_id")
        if not oid or oid in actual:
            raise RuntimeError("通讯录 open_id 缺失或对应多个 user_id")
        actual.add(oid)
        if oid not in identities:
            raise RuntimeError("通讯录存在员工列表未返回的账号")
        if "is_agent" in user and is_agent(user) != identities[oid]:
            raise RuntimeError("通讯录与员工列表的 AI 同事标记不一致")
        if not identities[oid]:
            humans.append(user)
    missing = expected - actual
    if missing:
        raise RuntimeError(f"用户数据不完整: 通讯录缺少 {len(missing)} 名真人成员")
    return humans


def export_departments_to_csv(dept_list, dept_map):
    """导出部门层级结构到CSV"""
    # 获取项目根目录
    script_dir = os.path.dirname(os.path.abspath(__file__))
    output_dir = os.path.join(script_dir, 'output')
    
    os.makedirs(output_dir, exist_ok=True)
    output_file = os.path.join(output_dir, 'feishu_departments.csv')
    
    with open(output_file, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=["dept_id", "dept_name", "parent_dept_id", "parent_dept_name", "level"])
        writer.writeheader()
        
        for dept in dept_list:
            # 添加父部门名称
            parent_id = dept["parent_dept_id"]
            dept["parent_dept_name"] = dept_map.get(parent_id, "根部门" if parent_id == "0" else "")
            writer.writerow(dept)
    
    print(f"已导出 {len(dept_list)} 个部门到 {output_file}")

if __name__ == "__main__":
    # 校验环境变量
    if not APP_ID or not APP_SECRET:
        print("错误: 请在 .env 文件中配置 FEISHU_APP_ID 和 FEISHU_APP_SECRET")
        exit(1)
    
    # 获取项目根目录
    script_dir = os.path.dirname(os.path.abspath(__file__))
    output_dir = os.path.join(script_dir, 'output')
    
    try:
        token = get_tenant_access_token()
        
        # 获取企业总人数
        total_user_count = get_total_user_count(token)
        
        # 先获取企业名称
        tenant_name = None
        try:
            tenant_url = "https://open.feishu.cn/open-apis/tenant/v2/tenant/query"
            headers = {"Authorization": f"Bearer {token}"}
            tenant_response = request_with_retry("GET", tenant_url, headers=headers)
            if tenant_response.status_code == 200:
                tenant_data = tenant_response.json()
                if tenant_data.get("code") == 0:
                    tenant_name = tenant_data.get("data", {}).get("tenant", {}).get("name")
                    
                    # 更新 .env 文件中的企业名称
                    if tenant_name:
                        env_file = os.path.join(script_dir, '.env')
                        
                        if os.path.exists(env_file):
                            with open(env_file, 'r', encoding='utf-8') as f:
                                lines = f.readlines()
                            
                            # 查找并更新 FEISHU_COMPANY_NAME
                            found = False
                            for i, line in enumerate(lines):
                                if line.strip().startswith('FEISHU_COMPANY_NAME='):
                                    lines[i] = f'FEISHU_COMPANY_NAME={tenant_name}\n'
                                    found = True
                                    break
                            
                            # 如果没找到，添加到文件末尾
                            if not found:
                                if lines and not lines[-1].endswith('\n'):
                                    lines[-1] += '\n'
                                lines.append(f'FEISHU_COMPANY_NAME={tenant_name}\n')
                            
                            with open(env_file, 'w', encoding='utf-8') as f:
                                f.writelines(lines)
        except Exception as e:
            print(f"获取企业名称失败: {e}")
        
        # 显示开始信息
        if tenant_name:
            print(f"正在从 {tenant_name} 获取通讯录信息...")
        else:
            print("正在获取通讯录信息...")
        
        # 获取部门信息
        dept_map, dept_list = get_department_info(token)
        
        # 业务部门用于导出。独立查询包含内置部门的全量名单用于核对。
        all_departments = list_departments(token, with_agents=True)
        if not dept_map or not dept_map.keys() <= all_departments.keys():
            raise RuntimeError("业务部门为空或部门列表不一致")
        identities = get_directory_identities(token, all_departments)

        # 获取用户信息（传递部门ID列表）
        use_sequential = os.getenv("SEQUENTIAL_MODE", "false").lower() == "true"
        users, total_fetched = get_all_users(token, list(dept_map), sequential=use_sequential)
        print(f"API返回总数(含重复): {total_fetched}")
        users = validate_users(users, identities, total_user_count)

        # 为每个用户添加部门名称
        for user in users:
            dept_ids = user.get("department_ids", [])
            if dept_ids:
                dept_id = dept_ids[0]
                # 如果部门ID为0，部门名称为空
                if dept_id == "0":
                    user["department_name"] = ""
                else:
                    user["department_name"] = dept_map.get(dept_id, "")
            else:
                # 没有部门时，部门名称为空
                user["department_name"] = ""
        
        # 两份 CSV 只在校验通过后写出。
        export_departments_to_csv(dept_list, dept_map)
        export_to_csv(users, dept_map)

    except Exception as e:
        print(f"\n❌ 飞书数据获取失败: {e}")
        print("正在清理已生成的CSV文件...")
        
        # 删除可能已生成的CSV文件
        csv_files = [
            os.path.join(output_dir, 'feishu_users.csv'),
            os.path.join(output_dir, 'feishu_departments.csv')
        ]
        
        for csv_file in csv_files:
            if os.path.exists(csv_file):
                os.remove(csv_file)
                print(f"  已删除: {csv_file}")
        
        print("数据获取失败，请稍后重试")
        exit(1)
