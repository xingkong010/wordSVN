"""
WordVCS - SVN 版本控制核心引擎
实现单人版本控制的 7 大核心指令 + 分支操作。
支持多工作区（多文档独立管理）。
"""

import os
import json
import shutil
import hashlib
from datetime import datetime
import config


class WordVCS:
    """单人 Word 文档版本控制器核心类"""

    def __init__(self):
        self.doc_name = config.DEFAULT_DOC_NAME
        self.ws_name = None  # 当前工作区名（None 表示未绑定）

    # ===================== 内部辅助方法 =====================

    def _read_local_meta(self):
        """读取本地元数据"""
        path = config.get_local_meta_file(self.ws_name)
        if not os.path.exists(path):
            return None
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)

    def _write_local_meta(self, meta):
        """写入本地元数据"""
        path = config.get_local_meta_file(self.ws_name)
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path, "w", encoding="utf-8") as f:
            json.dump(meta, f, indent=2, ensure_ascii=False)

    def _read_repo_log(self):
        """读取仓库全局日志"""
        if not os.path.exists(config.REPO_META_LOG):
            return {"versions": [], "branches": {}}
        with open(config.REPO_META_LOG, "r", encoding="utf-8") as f:
            return json.load(f)

    def _write_repo_log(self, log_data):
        """写入仓库全局日志"""
        os.makedirs(os.path.dirname(config.REPO_META_LOG), exist_ok=True)
        with open(config.REPO_META_LOG, "w", encoding="utf-8") as f:
            json.dump(log_data, f, indent=2, ensure_ascii=False)

    def _file_hash(self, filepath):
        """计算文件的 MD5 哈希"""
        if not os.path.exists(filepath):
            return ""
        hash_md5 = hashlib.md5()
        with open(filepath, "rb") as f:
            for chunk in iter(lambda: f.read(8192), b""):
                hash_md5.update(chunk)
        return hash_md5.hexdigest()

    def _is_initialized(self):
        """检查当前工作区是否已初始化"""
        if self.ws_name is None:
            return False
        return (os.path.exists(config.get_workspace_meta_dir(self.ws_name))
                and os.path.exists(config.get_baseline_file(self.ws_name))
                and os.path.exists(config.get_local_meta_file(self.ws_name)))

    def _get_doc_path(self):
        """获取当前工作区文档路径"""
        return config.get_workspace_doc(self.doc_name, self.ws_name)

    def _get_baseline_path(self):
        """获取当前基线文件路径"""
        return config.get_baseline_file(self.ws_name)

    # ===================== 七大核心指令 =====================

    def checkout(self, source_file, ws_name, doc_name=None):
        """
        创建新工作区并初始化。

        Args:
            source_file: 源 docx 文件完整路径（任意位置）
            ws_name: 工作区名称（用于标识）
            doc_name: 工作区内的文档名（默认取源文件名）

        Returns:
            dict: {"success": bool, "message": str}
        """
        # 验证源文件
        source_file = os.path.abspath(source_file)
        if not os.path.exists(source_file):
            return {"success": False, "message": f"源文件不存在: {source_file}"}

        # 工作区名称校验
        ws_name = ws_name.strip()
        if not ws_name:
            return {"success": False, "message": "工作区名称不能为空"}

        # 文档名
        name = doc_name or os.path.basename(source_file)

        # 检查工作区是否已存在
        ws_dir = config.get_workspace_dir(ws_name)
        if os.path.exists(config.get_local_meta_file(ws_name)):
            return {"success": False, "message": f"工作区 [{ws_name}] 已存在"}

        # 绑定
        self.ws_name = ws_name
        self.doc_name = name

        # 1. 创建目录结构
        os.makedirs(ws_dir, exist_ok=True)
        os.makedirs(config.get_workspace_meta_dir(ws_name), exist_ok=True)
        os.makedirs(config.REPO_DIR, exist_ok=True)
        os.makedirs(config.DIFF_TEMP_DIR, exist_ok=True)

        # 2. 复制源文件到工作区
        doc_path = config.get_workspace_doc(name, ws_name)
        shutil.copy2(source_file, doc_path)

        # 3. 复制到仓库作为 rev_000
        rev0_path = config.get_repo_revision_file(0)
        # 检查全局仓库是否已初始化
        if not os.path.exists(config.REPO_META_LOG):
            shutil.copy2(source_file, rev0_path)

        # 4. 创建本地基线
        baseline_path = config.get_baseline_file(ws_name)
        shutil.copy2(source_file, baseline_path)

        # 5. 初始化本地元数据
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        local_meta = {
            "current_revision": 0,
            "doc_name": name,
            "last_commit_time": now,
            "current_branch": "main",
            "workspace_name": ws_name
        }
        self._write_local_meta(local_meta)

        # 6. 初始化或追加仓库日志
        repo_log = self._read_repo_log()
        if not repo_log.get("versions"):
            repo_log["versions"] = []
            repo_log["branches"] = {}
            repo_log["versions"].append({
                "revision": 0,
                "timestamp": now,
                "message": f"初始版本 [{ws_name}]",
                "file": "rev_000.docx",
                "size_bytes": os.path.getsize(source_file),
                "branch": "main",
                "workspace": ws_name
            })
            repo_log["branches"]["main"] = {
                "name": "main",
                "created_from_rev": None,
                "created_time": now,
                "head_revision": 0
            }
        else:
            new_rev = len(repo_log["versions"])
            repo_log["versions"].append({
                "revision": new_rev,
                "timestamp": now,
                "message": f"初始版本 [{ws_name}]",
                "file": f"rev_{new_rev:03d}.docx",
                "size_bytes": os.path.getsize(source_file),
                "branch": "main",
                "workspace": ws_name
            })
            local_meta["current_revision"] = new_rev
            self._write_local_meta(local_meta)

        self._write_repo_log(repo_log)

        return {
            "success": True,
            "message": f"工作区 [{ws_name}] 初始化成功 | 文档: {name} | 路径: {ws_dir}"
        }

    def load_workspace(self, ws_name):
        """
        加载已有工作区（不创建新的，仅切换当前上下文）。

        Args:
            ws_name: 工作区名称

        Returns:
            dict: {"success": bool, "message": str}
        """
        meta_file = config.get_local_meta_file(ws_name)
        if not os.path.exists(meta_file):
            return {"success": False, "message": f"工作区 [{ws_name}] 不存在"}

        self.ws_name = ws_name
        meta = self._read_local_meta()
        self.doc_name = meta.get("doc_name", config.DEFAULT_DOC_NAME)

        return {
            "success": True,
            "message": f"已加载工作区 [{ws_name}] | 文档: {self.doc_name}"
        }

    def status(self):
        """状态检测 - 对比当前文件与基线文件"""
        if not self._is_initialized():
            return {"modified": False, "current_revision": -1,
                    "current_branch": "main",
                    "doc_name": "", "last_commit_time": "",
                    "workspace_name": "", "detail": "工作区未初始化"}

        meta = self._read_local_meta()
        if not meta:
            return {"modified": False, "current_revision": -1,
                    "current_branch": "main",
                    "doc_name": "", "last_commit_time": "",
                    "workspace_name": "", "detail": "元数据缺失"}

        doc_path = self._get_doc_path()
        if not os.path.exists(doc_path):
            return {"modified": False,
                    "current_revision": meta.get("current_revision", 0),
                    "current_branch": meta.get("current_branch", "main"),
                    "doc_name": meta.get("doc_name", ""),
                    "last_commit_time": meta.get("last_commit_time", ""),
                    "workspace_name": self.ws_name,
                    "detail": "工作文档不存在"}

        current_hash = self._file_hash(doc_path)
        base_hash = self._file_hash(self._get_baseline_path())

        modified = (current_hash != base_hash)
        return {
            "modified": modified,
            "current_revision": meta.get("current_revision", 0),
            "current_branch": meta.get("current_branch", "main"),
            "doc_name": meta.get("doc_name", ""),
            "last_commit_time": meta.get("last_commit_time", ""),
            "workspace_name": self.ws_name,
            "detail": "文件已修改" if modified else "无修改"
        }

    def diff(self):
        """完整格式差异对比"""
        if not self._is_initialized():
            return {"success": False, "message": "工作区未初始化", "diff_file": ""}

        st = self.status()
        if not st["modified"]:
            return {"success": False, "message": "文件未修改，无需对比", "diff_file": ""}

        doc_path = self._get_doc_path()
        try:
            from word_compare import compare_documents
            diff_result = compare_documents(self._get_baseline_path(), doc_path)
            if diff_result:
                return {"success": True, "message": f"对比完成: {diff_result}",
                        "diff_file": diff_result}
            else:
                return {"success": False, "message": "对比失败", "diff_file": ""}
        except Exception as e:
            return {"success": False, "message": f"对比异常: {e}", "diff_file": ""}

    def commit(self, message=""):
        """版本提交（原子操作）"""
        if not self._is_initialized():
            return {"success": False, "message": "工作区未初始化", "revision": -1}

        st = self.status()
        if not st["modified"]:
            return {"success": False, "message": "文件未修改，无需提交",
                    "revision": st["current_revision"]}

        doc_path = self._get_doc_path()
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        meta = self._read_local_meta()
        current_branch = meta.get("current_branch", "main")
        new_revision = meta["current_revision"] + 1

        try:
            rev_path = config.get_repo_revision_file(new_revision)
            shutil.copy2(doc_path, rev_path)
            shutil.copy2(doc_path, self._get_baseline_path())

            meta["current_revision"] = new_revision
            meta["last_commit_time"] = now
            self._write_local_meta(meta)

            repo_log = self._read_repo_log()
            repo_log["versions"].append({
                "revision": new_revision,
                "timestamp": now,
                "message": message or f"版本 {new_revision} 提交",
                "file": f"rev_{new_revision:03d}.docx",
                "size_bytes": os.path.getsize(doc_path),
                "branch": current_branch,
                "workspace": self.ws_name
            })

            if "branches" not in repo_log:
                repo_log["branches"] = {}
            if current_branch not in repo_log["branches"]:
                repo_log["branches"][current_branch] = {
                    "name": current_branch, "created_from_rev": None,
                    "created_time": now, "head_revision": new_revision
                }
            else:
                repo_log["branches"][current_branch]["head_revision"] = new_revision

            self._write_repo_log(repo_log)

            return {
                "success": True,
                "message": f"提交成功 | 分支: {current_branch} | 版本: rev_{new_revision:03d}",
                "revision": new_revision, "branch": current_branch
            }
        except Exception as e:
            try:
                rev_path = config.get_repo_revision_file(new_revision)
                if os.path.exists(rev_path):
                    os.remove(rev_path)
            except Exception:
                pass
            return {"success": False, "message": f"提交失败: {e}", "revision": -1}

    def revert(self):
        """撤销本地修改"""
        if not self._is_initialized():
            return {"success": False, "message": "工作区未初始化"}
        st = self.status()
        if not st["modified"]:
            return {"success": False, "message": "文件未修改，无需撤销"}
        doc_path = self._get_doc_path()
        try:
            shutil.copy2(self._get_baseline_path(), doc_path)
            return {"success": True, "message": "已撤销所有本地修改"}
        except Exception as e:
            return {"success": False, "message": f"撤销失败: {e}"}

    def log(self, branch=None, workspace=None):
        """版本日志查询"""
        if not os.path.exists(config.REPO_META_LOG):
            return []
        repo_log = self._read_repo_log()
        versions = repo_log.get("versions", [])
        if workspace:
            versions = [v for v in versions if v.get("workspace") == workspace]
        if branch:
            versions = [v for v in versions if v.get("branch") == branch]
        return versions

    def restore(self, revision):
        """历史版本回退"""
        if not self._is_initialized():
            return {"success": False, "message": "工作区未初始化"}
        rev_path = config.get_repo_revision_file(revision)
        if not os.path.exists(rev_path):
            return {"success": False, "message": f"版本文件不存在: rev_{revision:03d}"}

        meta = self._read_local_meta()
        doc_path = self._get_doc_path()
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        try:
            shutil.copy2(rev_path, doc_path)
            shutil.copy2(rev_path, self._get_baseline_path())

            meta["current_revision"] = revision
            meta["last_commit_time"] = now
            self._write_local_meta(meta)

            repo_log = self._read_repo_log()
            new_rev = len(repo_log["versions"])
            repo_log["versions"].append({
                "revision": new_rev, "timestamp": now,
                "message": f"回退到版本 rev_{revision:03d}",
                "file": f"rev_{new_rev:03d}.docx",
                "size_bytes": os.path.getsize(doc_path),
                "restored_from": revision,
                "branch": meta.get("current_branch", "main"),
                "workspace": self.ws_name
            })
            self._write_repo_log(repo_log)

            meta["current_revision"] = new_rev
            self._write_local_meta(meta)

            return {"success": True,
                    "message": f"已回退到 rev_{revision:03d}（保存为新版本 rev_{new_rev:03d}）"}
        except Exception as e:
            return {"success": False, "message": f"回退失败: {e}"}

    # ===================== 分支操作 =====================

    def create_branch(self, branch_name, from_revision):
        """从指定版本创建新分支"""
        if not self._is_initialized():
            return {"success": False, "message": "工作区未初始化"}
        if not branch_name or not branch_name.strip():
            return {"success": False, "message": "分支名称不能为空"}
        branch_name = branch_name.strip()
        if branch_name == "main":
            return {"success": False, "message": "不能创建名为 main 的分支"}

        repo_log = self._read_repo_log()
        branches = repo_log.get("branches", {})
        if branch_name in branches:
            return {"success": False, "message": f"分支 {branch_name} 已存在"}

        from_path = config.get_repo_revision_file(from_revision)
        if not os.path.exists(from_path):
            return {"success": False, "message": f"版本文件不存在: rev_{from_revision:03d}"}

        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        branches[branch_name] = {
            "name": branch_name, "created_from_rev": from_revision,
            "created_time": now, "head_revision": from_revision
        }
        repo_log["branches"] = branches
        self._write_repo_log(repo_log)
        return {"success": True,
                "message": f"分支 {branch_name} 创建成功（从 rev_{from_revision:03d}）"}

    def switch_branch(self, branch_name):
        """切换到指定分支"""
        if not self._is_initialized():
            return {"success": False, "message": "工作区未初始化"}

        repo_log = self._read_repo_log()
        branches = repo_log.get("branches", {})
        if branch_name not in branches:
            return {"success": False, "message": f"分支 {branch_name} 不存在"}

        head_rev = branches[branch_name]["head_revision"]
        rev_path = config.get_repo_revision_file(head_rev)
        if not os.path.exists(rev_path):
            return {"success": False, "message": f"版本文件不存在: rev_{head_rev:03d}"}

        meta = self._read_local_meta()
        doc_path = self._get_doc_path()
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        try:
            shutil.copy2(rev_path, doc_path)
            shutil.copy2(rev_path, self._get_baseline_path())
            meta["current_branch"] = branch_name
            meta["current_revision"] = head_rev
            meta["last_commit_time"] = now
            self._write_local_meta(meta)
            return {"success": True,
                    "message": f"已切换到分支 {branch_name}（rev_{head_rev:03d}）"}
        except Exception as e:
            return {"success": False, "message": f"切换失败: {e}"}

    def list_branches(self):
        """列出所有分支"""
        if not os.path.exists(config.REPO_META_LOG):
            return []
        repo_log = self._read_repo_log()
        branches = repo_log.get("branches", {})
        return [
            {"name": n, "created_from_rev": i.get("created_from_rev"),
             "head_revision": i.get("head_revision", 0),
             "created_time": i.get("created_time", "")}
            for n, i in branches.items()
        ]
