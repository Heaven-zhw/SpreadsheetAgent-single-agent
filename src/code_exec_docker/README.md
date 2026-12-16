## Python 执行服务

在已激活的 conda 环境中运行：

```bash
conda activate spreadsheetagent
cd /mnt/data/zhw/SpreadsheetAgent-single-agent/src/code_exec_docker
bash start_jupyter_server.sh
```

默认端口为 `18087`；可用 `bash start_jupyter_server.sh 18090` 指定其他端口。
任务的 `--code_exec_url` 应与之对应，例如 `127.0.0.1:18090`。
脚本会定位自身目录，因此也可以从项目根目录用相对路径调用。

服务仍使用 Docker 镜像 `docker.io/xingyaoww/codeact-executor` 运行 Jupyter。
每个 conversation ID 对应持久内核，客户端传入的原始数据目录和结果目录直接挂载到容器。
模型请求由主进程发送，Python 代码在容器执行。

如尚无镜像，可先执行：

```bash
docker pull docker.io/xingyaoww/codeact-executor
```
