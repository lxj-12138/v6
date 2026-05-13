import requests
import json
import os
from bs4 import BeautifulSoup
from app_paths import API_CONFIG_FILE, PROMPT_CONFIG_FILE

class AIService:
    def __init__(self, config_file=None, config_name=None):
        self.config_file = str(config_file or API_CONFIG_FILE)
        self.config_name = config_name
        self.config = self.load_config()
        
    def load_config(self):
        if os.path.exists(self.config_file):
            try:
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    config_data = json.load(f)
                    if self.config_name and 'configs' in config_data:
                        return config_data['configs'].get(self.config_name, {})
                    elif 'url' in config_data:  # 兼容旧配置格式
                        return config_data
            except Exception as e:
                print(f"加载配置失败: {e}")
        return {}
    
    def get_all_configs(self):
        if os.path.exists(self.config_file):
            try:
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    config_data = json.load(f)
                    if 'configs' in config_data:
                        return list(config_data['configs'].keys())
            except Exception as e:
                print(f"加载配置列表失败: {e}")
        return []
    
    def save_config(self, config_name, config):
        try:
            if os.path.exists(self.config_file):
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    config_data = json.load(f)
            else:
                config_data = {}
            
            if 'configs' not in config_data:
                config_data['configs'] = {}
            
            config_data['configs'][config_name] = config
            
            os.makedirs(os.path.dirname(self.config_file), exist_ok=True)
            with open(self.config_file, 'w', encoding='utf-8') as f:
                json.dump(config_data, f, ensure_ascii=False, indent=2)
            
            return True
        except Exception as e:
            print(f"保存配置失败: {e}")
            return False
    
    def get_current_config(self):
        if os.path.exists(self.config_file):
            try:
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    config_data = json.load(f)
                    return config_data.get('current_config', '')
            except Exception as e:
                print(f"读取当前配置失败: {e}")
        return ''

    def save_current_config(self, config_name):
        try:
            if os.path.exists(self.config_file):
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    config_data = json.load(f)
            else:
                config_data = {}

            config_data['current_config'] = config_name

            os.makedirs(os.path.dirname(self.config_file), exist_ok=True)
            with open(self.config_file, 'w', encoding='utf-8') as f:
                json.dump(config_data, f, ensure_ascii=False, indent=2)

            return True
        except Exception as e:
            print(f"保存当前配置失败: {e}")
            return False

    def delete_config(self, config_name):
        try:
            if os.path.exists(self.config_file):
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    config_data = json.load(f)
                
                if 'configs' in config_data and config_name in config_data['configs']:
                    del config_data['configs'][config_name]
                    
                    os.makedirs(os.path.dirname(self.config_file), exist_ok=True)
                    with open(self.config_file, 'w', encoding='utf-8') as f:
                        json.dump(config_data, f, ensure_ascii=False, indent=2)
                    
                    return True
            return False
        except Exception as e:
            print(f"删除配置失败: {e}")
            return False
        
    def generate_content_stream(self, prompt, reference_material=None, template_name=None, template_content=None, current_content=None, callback=None):
        """流式生成内容，通过callback实时返回生成的内容"""
        if not self.config:
            if callback:
                callback({"error": "API配置未设置，请先在API设置中配置"})
            return {"error": "API配置未设置，请先在API设置中配置"}

        base_url = self.config.get('url', '')
        api_key = self.config.get('api_key', '')
        model = self.config.get('model', 'deepseek-chat')
        provider = self.config.get('provider', 'openai')

        if not base_url or not api_key:
            if callback:
                callback({"error": "API URL或API Key未设置"})
            return {"error": "API URL或API Key未设置"}

        try:
            system_prompt = self._build_system_prompt(template_name, template_content)
            user_prompt = self._build_user_prompt(prompt, reference_material, current_content)

            # 构建URL
            url = base_url.rstrip('/')
            if not url.endswith('/chat/completions'):
                url = f"{url}/chat/completions"

            headers = {
                'Content-Type': 'application/json',
                'Authorization': f'Bearer {api_key}'
            }

            data = {
                'model': model,
                'messages': [
                    {'role': 'system', 'content': system_prompt},
                    {'role': 'user', 'content': user_prompt}
                ],
                'temperature': 0.7,
                'max_tokens': 16384,
                'stream': True  # 启用流式输出
            }

            # 发起流式请求
            response = requests.post(url, headers=headers, json=data, stream=True, timeout=300)
            response.raise_for_status()

            full_content = ""
            finish_reason = None

            # 逐行读取流式响应
            for line in response.iter_lines():
                if line:
                    line = line.decode('utf-8')
                    if line.startswith('data: '):
                        line = line[6:]  # 移除 'data: ' 前缀

                        if line.strip() == '[DONE]':
                            break

                        try:
                            chunk = json.loads(line)
                            if 'choices' in chunk and len(chunk['choices']) > 0:
                                delta = chunk['choices'][0].get('delta', {})
                                content = delta.get('content', '')
                                fr = chunk['choices'][0].get('finish_reason')
                                if fr:
                                    finish_reason = fr

                                if content:
                                    full_content += content
                                    # 通过回调实时返回内容
                                    if callback:
                                        callback({"success": True, "content": full_content, "delta": content})
                        except json.JSONDecodeError:
                            continue

            result = {"success": True, "content": full_content}
            if finish_reason == 'length':
                result['truncated'] = True
                result['warning'] = '输出因达到 token 上限而被截断，文档可能不完整。建议减少参考材料或拆分任务。'
            return result

        except requests.exceptions.Timeout:
            error_result = {"error": "请求超时，请检查网络连接"}
            if callback:
                callback(error_result)
            return error_result
        except requests.exceptions.RequestException as e:
            error_result = {"error": f"请求失败: {str(e)}"}
            if callback:
                callback(error_result)
            return error_result
        except Exception as e:
            error_result = {"error": f"生成失败: {str(e)}"}
            if callback:
                callback(error_result)
            return error_result

    def generate_content(self, prompt, reference_material=None, template_name=None, template_content=None, current_content=None):
        if not self.config:
            return {"error": "API配置未设置，请先在API设置中配置"}

        base_url = self.config.get('url', '')
        api_key = self.config.get('api_key', '')
        model = self.config.get('model', 'deepseek-chat')
        provider = self.config.get('provider', 'openai')

        if not base_url or not api_key:
            return {"error": "API URL或API Key未设置"}

        try:
            system_prompt = self._build_system_prompt(template_name, template_content)
            user_prompt = self._build_user_prompt(prompt, reference_material, current_content)

            # 根据不同的提供商构建请求
            if provider == 'openai' or provider == 'deepseek':
                # OpenAI兼容格式（包括DeepSeek、Azure等）
                url = base_url.rstrip('/')
                if not url.endswith('/chat/completions'):
                    url = f"{url}/chat/completions"

                headers = {
                    'Content-Type': 'application/json',
                    'Authorization': f'Bearer {api_key}'
                }

                data = {
                    'model': model,
                    'messages': [
                        {'role': 'system', 'content': system_prompt},
                        {'role': 'user', 'content': user_prompt}
                    ],
                    'temperature': 0.7,
                    'max_tokens': 16384
                }
            elif provider == 'doubao':
                # 豆包API格式
                url = base_url.rstrip('/')
                if not url.endswith('/chat/completions'):
                    url = f"{url}/chat/completions"

                headers = {
                    'Content-Type': 'application/json',
                    'Authorization': f'Bearer {api_key}'
                }

                data = {
                    'model': model,
                    'messages': [
                        {'role': 'system', 'content': system_prompt},
                        {'role': 'user', 'content': user_prompt}
                    ],
                    'temperature': 0.7,
                    'max_tokens': 16384
                }
            else:
                # 默认使用OpenAI兼容格式
                url = base_url.rstrip('/')
                if not url.endswith('/chat/completions'):
                    url = f"{url}/chat/completions"

                headers = {
                    'Content-Type': 'application/json',
                    'Authorization': f'Bearer {api_key}'
                }

                data = {
                    'model': model,
                    'messages': [
                        {'role': 'system', 'content': system_prompt},
                        {'role': 'user', 'content': user_prompt}
                    ],
                    'temperature': 0.7,
                    'max_tokens': 16384
                }

            response = requests.post(url, headers=headers, json=data, timeout=60)
            response.raise_for_status()

            result = response.json()

            # 处理不同提供商的响应格式
            if provider == 'openai' or provider == 'deepseek' or provider == 'doubao':
                if 'choices' in result and len(result['choices']) > 0:
                    content = result['choices'][0]['message']['content']
                    finish_reason = result['choices'][0].get('finish_reason', '')
                    res = {"success": True, "content": content}
                    if finish_reason == 'length':
                        res['truncated'] = True
                        res['warning'] = '输出因达到 token 上限而被截断，文档可能不完整。建议减少参考材料或拆分任务。'
                    return res
                else:
                    return {"error": "API返回格式异常"}
            else:
                # 默认处理
                if 'choices' in result and len(result['choices']) > 0:
                    content = result['choices'][0]['message']['content']
                    return {"success": True, "content": content}
                else:
                    return {"error": "API返回格式异常"}

        except requests.exceptions.Timeout:
            return {"error": "请求超时，请检查网络连接"}
        except requests.exceptions.RequestException as e:
            return {"error": f"请求失败: {str(e)}"}
        except Exception as e:
            return {"error": f"生成失败: {str(e)}"}
            
    def _build_system_prompt(self, template_name=None, template_content=None):
        prompt_file = str(PROMPT_CONFIG_FILE)
        if os.path.exists(prompt_file):
            try:
                with open(prompt_file, 'r', encoding='utf-8') as f:
                    system_prompt = f.read()
            except Exception as e:
                print(f"读取提示词配置失败: {e}")
                system_prompt = "你是一个专业的采购文件编制助手。"
        else:
            system_prompt = "你是一个专业的采购文件编制助手。"
            
        if template_name:
            system_prompt += f"\n\n当前使用的模板: {template_name}"
            
        if template_content:
            system_prompt += f"\n\n模板内容:\n{template_content}"
            if 'page-break' in template_content.lower():
                system_prompt += (
                    "\n\nTemplate page-break rule: the selected template contains page breaks. "
                    "Keep every page break in the same relative position by outputting "
                    "<div class=\"page-break\" style=\"page-break-before: always;\"></div>. "
                    "Do not remove or replace these page-break markers."
                )
            
        table_summary = self._extract_template_table_summary(template_content)
        if table_summary:
            system_prompt += (
                "\n\n模板表格硬性要求：检测到所选模板包含表格。最终输出必须包含对应的 "
                "<table><tr><td> 结构，不能把表格改写为普通段落、列表或纯文本。"
                "即使模板表格中的数据行为空，也必须保留表格并根据用户需求生成合理的数据行。"
                "每个单元格必须使用 <td style=\"border: 1px solid black; padding: 6px 8px;\">。"
                "表格列数、表头和字段组织方式必须参考以下结构：\n"
                f"{table_summary}\n\n"
                "合并单元格规则：如果模板有合并单元格（colspan/rowspan），"
                "必须在对应 <td> 上添加 colspan 或 rowspan 属性来保持相同结构，"
                "不要将合并单元格的内容拆分为多个独立单元格。"
                "例如：<td colspan=\"2\" style=\"...\">跨两列的标题</td>"
            )

        return system_prompt

    def _extract_template_table_summary(self, template_content):
        try:
            soup = BeautifulSoup(template_content or "", 'html.parser')
            summaries = []
            for index, table in enumerate(soup.find_all('table'), 1):
                all_rows = table.find_all('tr')
                max_cols = 0
                rows = []
                has_merge = False
                merge_details = []
                for row_idx, row in enumerate(all_rows):
                    cells = row.find_all(['td', 'th'])
                    cell_texts = []
                    for cell in cells:
                        txt = cell.get_text(" ", strip=True) or "[待填写]"
                        colspan = int(cell.get('colspan', 1))
                        rowspan = int(cell.get('rowspan', 1))
                        if colspan > 1:
                            has_merge = True
                            merge_details.append(
                                f"  - 第{row_idx+1}行 \"{txt}\" 横向合并 {colspan} 列"
                            )
                            txt = f"[合并{colspan}列] {txt}"
                        if rowspan > 1:
                            has_merge = True
                            merge_details.append(
                                f"  - 第{row_idx+1}行 \"{txt}\" 纵向合并 {rowspan} 行"
                            )
                            txt = f"[合并{rowspan}行] {txt}"
                        cell_texts.append(txt)
                    max_cols = max(max_cols, sum(
                        int(c.get('colspan', 1)) for c in cells
                    ))
                    if cell_texts and any(c.strip() for c in cell_texts):
                        rows.append(" | ".join(cell_texts))
                if not all_rows:
                    continue
                summary_lines = [
                    f"表格{index}: {len(all_rows)}行 x {max_cols}列",
                ]
                if has_merge:
                    summary_lines.append("⚠ 此表格包含合并单元格，必须保留合并结构：")
                    summary_lines.extend(merge_details[:10])
                summary_lines.append("非空行/表头示例:")
                summary_lines.extend(rows[:6] or ["[模板为空表，请按列数生成内容行]"])
                summaries.append("\n".join(summary_lines))
            return "\n\n".join(summaries)
        except Exception:
            return ""
        
    def _build_user_prompt(self, prompt, reference_material=None, current_content=None):
        if current_content:
            user_prompt = f"当前文档内容:\n{current_content}\n\n"
            user_prompt += f"修改需求: {prompt}\n"
        else:
            user_prompt = f"用户需求: {prompt}\n"
        
        if reference_material:
            user_prompt += f"\n参考材料:\n{reference_material}\n"
            
        if current_content:
            user_prompt += "\n请根据修改需求对当前文档进行修订，保持文档的整体结构和风格一致。"
        else:
            user_prompt += "\n请根据以上信息生成符合要求的采购文件。"
        
        return user_prompt
        
    def test_connection(self):
        if not self.config:
            return {"success": False, "message": "API配置未设置"}
            
        try:
            result = self.generate_content("测试连接", template_content="测试模板内容")
            if "error" in result:
                return {"success": False, "message": result["error"]}
            return {"success": True, "message": "连接成功"}
        except Exception as e:
            return {"success": False, "message": f"连接失败: {str(e)}"}
