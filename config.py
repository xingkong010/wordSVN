"""
WordVCS - 全局路径配置
管理项目中所有目录和文件的路径。
支持多工作区（多文档独立管理）。
"""

import os


def get_base_dir():
    """获取项目根目录（config.py 所在目录）"""
    return os.path.dirname(os.path.abspath(__file__))


# 项目根目录
BASE_DIR = get_base_dir()

# 所有工作区的父目录
WORKSPACE_PARENT = os.path.join(BASE_DIR, "workspace")

# 默认编辑文档名
DEFAULT_DOC_NAME = "test.docx"

# 中央版本仓库目录
REPO_DIR = os.path.join(BASE_DIR, "word_vcs_repo")

# 仓库全局日志
REPO_META_LOG = os.path.join(REPO_DIR, "meta_log.json")

# 差异对比临时文件目录
DIFF_TEMP_DIR = os.path.join(BASE_DIR, "diff_temp")

# 差异对比输出文件
DIFF_OUTPUT_FILE = os.path.join(DIFF_TEMP_DIR, "diff_result.docx")


def get_workspace_dir(ws_name=None):
    """获取指定工作区目录路径"""
    name = ws_name or "default"
    return os.path.join(WORKSPACE_PARENT, name)


def get_workspace_meta_dir(ws_name=None):
    """获取工作区元数据隐藏目录"""
    return os.path.join(get_workspace_dir(ws_name), ".word_vcs")


def get_baseline_file(ws_name=None):
    """获取基线文件路径"""
    return os.path.join(get_workspace_meta_dir(ws_name), "base.docx")


def get_local_meta_file(ws_name=None):
    """获取本地元数据文件路径"""
    return os.path.join(get_workspace_meta_dir(ws_name), "local_meta.json")


def get_workspace_doc(doc_name, ws_name=None):
    """获取工作区文档的完整路径"""
    return os.path.join(get_workspace_dir(ws_name), doc_name)


def get_repo_revision_file(revision):
    """获取仓库中指定版本文件的路径"""
    return os.path.join(REPO_DIR, f"rev_{revision:03d}.docx")


def list_workspaces():
    """列出所有已创建的工作区"""
    if not os.path.exists(WORKSPACE_PARENT):
        return []
    result = []
    for name in os.listdir(WORKSPACE_PARENT):
        ws_path = os.path.join(WORKSPACE_PARENT, name)
        meta_dir = os.path.join(ws_path, ".word_vcs")
        if os.path.isdir(ws_path) and os.path.isdir(meta_dir):
            meta_file = os.path.join(meta_dir, "local_meta.json")
            doc_name = "--"
            if os.path.exists(meta_file):
                import json
                with open(meta_file, "r", encoding="utf-8") as f:
                    m = json.load(f)
                    doc_name = m.get("doc_name", "--")
            result.append({"name": name, "path": ws_path, "doc_name": doc_name})
    return result
