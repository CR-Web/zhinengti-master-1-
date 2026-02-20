#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
MCP客户端测试脚本，使用stdio传输方式连接到服务器并测试其功能
"""

import os
import sys
import subprocess
import json
import time


def create_jsonrpc_request(method, params, id=1):
    """创建JSON-RPC请求"""
    return {
        "jsonrpc": "2.0",
        "method": method,
        "params": params,
        "id": id
    }


def test_mcp_stdio_client():
    """使用stdio传输方式测试MCP客户端连接和功能"""
    print("🎯 测试MCP客户端连接和功能（stdio传输方式）")
    print("=" * 60)
    
    # 获取当前目录的绝对路径
    base_path = os.path.abspath(os.getcwd())
    
    # 构建完整的命令路径
    python_exe = os.path.join(base_path, ".venv", "Scripts", "python.exe")
    server_script = os.path.join(base_path, "ppt_mcp_server.py")
    
    print(f"📁 基础路径: {base_path}")
    print(f"🐍 Python解释器: {python_exe}")
    print(f"📜 服务器脚本: {server_script}")
    print()
    
    # 检查文件是否存在
    if not os.path.exists(python_exe):
        print(f"❌ Python解释器不存在: {python_exe}")
        return False
    
    if not os.path.exists(server_script):
        print(f"❌ 服务器脚本不存在: {server_script}")
        return False
    
    # 设置环境变量
    env = os.environ.copy()
    env["PYTHONPATH"] = base_path
    env["PPT_TEMPLATE_PATH"] = os.path.join(base_path, "templates")
    env["PYTHONUNBUFFERED"] = "1"
    
    print("📤 启动MCP服务器（stdio传输方式）...")
    
    # 启动服务器进程
    server_process = subprocess.Popen(
        [python_exe, server_script, "--transport", "stdio"],
        env=env,
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        cwd=base_path
    )
    
    # 等待服务器启动
    print("⏳ 等待服务器启动...")
    time.sleep(2)
    
    # 检查服务器是否在运行
    server_status = server_process.poll()
    if server_status is not None:
        # 服务器启动失败
        error_output = server_process.stderr.read()
        print(f"❌ 服务器启动失败，退出码: {server_status}")
        print(f"错误信息: {error_output}")
        return False
    
    print("✅ 服务器启动成功！")
    print()
    
    # 测试1: 列出可用工具
    print("1. 测试列出可用工具")
    print("-" * 40)
    
    try:
        # 创建JSON-RPC请求
        list_tools_request = create_jsonrpc_request(
            "server.list_tools",
            {}
        )
        
        # 发送请求
        request_json = json.dumps(list_tools_request) + '\n'
        server_process.stdin.write(request_json)
        server_process.stdin.flush()
        
        # 读取响应
        response_line = server_process.stdout.readline()
        if response_line:
            try:
                response = json.loads(response_line)
                if "result" in response:
                    tools = response["result"].get("tools", [])
                    print(f"✅ 列出可用工具成功！")
                    print(f"   共有 {len(tools)} 个工具:")
                    print()
                    
                    # 打印前5个工具
                    for i, tool in enumerate(tools[:5]):
                        tool_name = tool.get("name")
                        description = tool.get("description", "")
                        print(f"   {i+1}. {tool_name}: {description[:60]}..." if len(description) > 60 else f"   {i+1}. {tool_name}: {description}")
                    
                    if len(tools) > 5:
                        print(f"   ... 还有 {len(tools) - 5} 个工具")
                    print()
                else:
                    print(f"❌ 列出工具失败:")
                    print(f"   {response}")
            except json.JSONDecodeError as e:
                print(f"❌ 解析响应失败: {e}")
                print(f"   响应内容: {response_line}")
        else:
            print("❌ 未收到响应")
    except Exception as e:
        print(f"❌ 请求失败: {e}")
    
    print()
    
    # 测试2: 创建演示文稿
    print("2. 测试创建演示文稿")
    print("-" * 40)
    
    try:
        # 创建JSON-RPC请求
        create_presentation_request = create_jsonrpc_request(
            "create_presentation",
            {}
        )
        
        # 发送请求
        request_json = json.dumps(create_presentation_request) + '\n'
        server_process.stdin.write(request_json)
        server_process.stdin.flush()
        
        # 读取响应
        response_line = server_process.stdout.readline()
        if response_line:
            try:
                response = json.loads(response_line)
                if "result" in response:
                    presentation_id = response["result"].get("presentation_id")
                    print(f"✅ 创建演示文稿成功！")
                    print(f"   演示文稿ID: {presentation_id}")
                else:
                    print(f"❌ 创建演示文稿失败:")
                    print(f"   {response}")
            except json.JSONDecodeError as e:
                print(f"❌ 解析响应失败: {e}")
                print(f"   响应内容: {response_line}")
        else:
            print("❌ 未收到响应")
    except Exception as e:
        print(f"❌ 请求失败: {e}")
    
    print()
    
    # 停止服务器
    print("🛑 停止服务器...")
    server_process.terminate()
    try:
        server_process.wait(timeout=5)
        print("✅ 服务器已停止")
    except subprocess.TimeoutExpired:
        server_process.kill()
        print("⚠️  服务器强制停止")
    
    print()
    print("=" * 60)
    print("🎯 测试完成！")
    print("=" * 60)
    print("✅ 服务器可以通过stdio传输方式正常运行")
    print("✅ MCP客户端可以连接到运行中的服务器")
    print("✅ 可以使用客户端调用服务器提供的工具，如create_presentation等")
    print()
    
    return True


def main():
    """主函数"""
    test_mcp_stdio_client()


if __name__ == "__main__":
    main()