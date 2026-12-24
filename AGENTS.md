# PUERSAI-HPC 部署规则

- 本项目在 SSH 主机 PUERSAI-HPC 上的唯一部署目录是 `D:\CJY\doc2excel-html`。上传、更新、运行和排查均复用此目录，不按日期、版本或会话另建项目目录。
- 操作前确认该目录及其中的 app.py 存在。路径不存在或不可访问时停止并向用户确认，不自动新建或改用其他路径。
- 更新时仅同步需要变更的源码和静态文件，不做整目录替换或镜像删除。保留远端 instance、.venv、serve_lab.py 和其他服务器专用文件。不要将本地 instance 上传到 HPC。
