"""
识别MCP服务器提供的工具数量和类型
"""
import subprocess
import json
import sys

def list_mcp_tools():
    """查询MCP服务的所有工具"""
    print("="*70)
    print("MCP服务工具识别")
    print("="*70)
    
    # MCP服务路径
    mcp_server_dir = r"E:\workandstudy\ppt_mcp_server\Office-PowerPoint-MCP-Server-main"
    mcp_server_script = "ppt_mcp_server.py"
    
    print(f"📋 MCP服务路径: {mcp_server_dir}")
    print(f"📋 MCP服务脚本: {mcp_server_script}")
    print()
    
    try:
        # 启动MCP服务
        print("🚀 启动MCP服务...")
        process = subprocess.Popen(
            [sys.executable, mcp_server_script],
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            cwd=mcp_server_dir
        )
        
        # 构建查询工具列表的命令
        cmd = {
            "jsonrpc": "2.0", 
            "id": 1, 
            "method": "tools/list"
        }
        
        # 发送命令
        cmd_str = json.dumps(cmd) + "\n"
        process.stdin.write(cmd_str)
        process.stdin.flush()
        
        # 读取响应
        response_line = process.stdout.readline()
        if response_line:
            try:
                response = json.loads(response_line.strip())
                
                if 'result' in response:
                    tools = response['result']
                    print(f"✅ MCP服务工具数量: {len(tools)}")
                    print()
                    
                    # 分类统计工具
                    tool_categories = {
                        'template_tools': [],
                        'content_tools': [],
                        'design_tools': [],
                        'file_tools': [],
                        'other_tools': []
                    }
                    
                    # 分析每个工具
                    for tool in tools:
                        tool_name = tool.get('name', 'Unknown')
                        tool_desc = tool.get('description', '')
                        
                        # 根据工具名称和描述分类
                        if 'template' in tool_name.lower() or 'slide' in tool_name.lower():
                            tool_categories['template_tools'].append(tool_name)
                        elif 'text' in tool_name.lower() or 'bullet' in tool_name.lower() or 'content' in tool_name.lower():
                            tool_categories['content_tools'].append(tool_name)
                        elif 'design' in tool_name.lower() or 'style' in tool_name.lower() or 'color' in tool_name.lower() or 'theme' in tool_name.lower():
                            tool_categories['design_tools'].append(tool_name)
                        elif 'save' in tool_name.lower() or 'file' in tool_name.lower() or 'presentation' in tool_name.lower():
                            tool_categories['file_tools'].append(tool_name)
                        else:
                            tool_categories['other_tools'].append(tool_name)
                    
                    # 显示分类结果
                    print("📊 工具分类统计:")
                    print(f"   模板工具: {len(tool_categories['template_tools'])}个")
                    print(f"   内容工具: {len(tool_categories['content_tools'])}个")
                    print(f"   设计工具: {len(tool_categories['design_tools'])}个")
                    print(f"   文件工具: {len(tool_categories['file_tools'])}个")
                    print(f"   其他工具: {len(tool_categories['other_tools'])}个")
                    print()
                    
                    # 显示所有工具列表
                    print("📋 所有工具列表:")
                    for i, tool in enumerate(tools, 1):
                        tool_name = tool.get('name', 'Unknown')
                        tool_desc = tool.get('description', '')
                        print(f"   {i}. {tool_name}")
                        if tool_desc:
                            print(f"      描述: {tool_desc[:60]}")
                        print()
                    
                    # 显示每个分类的详细工具
                    print("📋 模板工具详情:")
                    for i, tool_name in enumerate(tool_categories['template_tools'], 1):
                        print(f"   {i}. {tool_name}")
                    print()
                    
                    print("📋 内容工具详情:")
                    for i, tool_name in enumerate(tool_categories['content_tools'], 1):
                        print(f"   {i}. {tool_name}")
                    print()
                    
                    print("📋 设计工具详情:")
                    for i, tool_name in enumerate(tool_categories['design_tools'], 1):
                        print(f"   {i}. {tool_name}")
                    print()
                    
                    print("📋 文件工具详情:")
                    for i, tool_name in enumerate(tool_categories['file_tools'], 1):
                        print(f"   {i}. {tool_name}")
                    print()
                    
                    if tool_categories['other_tools']:
                        print("📋 其他工具详情:")
                        for i, tool_name in enumerate(tool_categories['other_tools'], 1):
                            print(f"   {i}. {tool_name}")
                    
                elif 'error' in response:
                    print(f"❌ MCP服务错误: {response['error']}")
                    
            except json.JSONDecodeError:
                print(f"⚠️ 收到非JSON响应: {response_line.strip()}")
        
        # 关闭输入流
        process.stdin.close()
        
        # 等待进程结束
        import time
        time.sleep(1)
        process.terminate()
        
    except Exception as e:
        print(f"❌ 查询失败: {str(e)}")
        import traceback
        print(traceback.format_exc())
    
    print()
    print("="*70)
    print("查询完成！")
    print("="*70)

if __name__ == "__main__":
    list_mcp_tools()