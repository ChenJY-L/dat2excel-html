# PUERSAI-HPC 部署规则

- 本项目在 SSH 主机 PUERSAI-HPC 上的唯一部署目录是 `D:\CJY\doc2excel-html`。上传、更新、运行和排查均复用此目录，不按日期、版本或会话另建项目目录。
- 操作前确认该目录及其中的 app.py 存在。路径不存在或不可访问时停止并向用户确认，不自动新建或改用其他路径。
- 统一流程：本地修改并测试 → 仅暂存本次变更 → git commit → git push origin master → HPC 在 master 上执行 git pull --ff-only origin master。禁止直接复制覆盖、镜像删除或在服务器上改源码。
- 拉取前检查分支、工作区和提交差异；若有未提交改动或分叉，停止并核对、备份，不强制重置。保留远端 instance、.venv、serve_lab.py 和其他服务器专用文件。不要将本地 instance 上传到 HPC。
- 拉取后核对本地、origin/master、HPC 的提交一致，检查工作区和服务。详见 README.md。
