# 小古文 Skill 在线同步服务 (`pptsync`)

用于托管 `.agents/skills/classical-ppt-simple` 的高频更新文件，提供在线增量同步与同事客户端同步状态看板，部署协议符合 Awesome Deploy v2。

- 项目部署名称（`app.subdomain`）：`pptsync`（名称是否可用尚待平台检查）
- 应用显示名称（`app.name`）：`小古文Skill同步`
- 清单版本（`schemaVersion`）：`2`

## 托管范围（方案 A：局部托管）

服务端通过 `manifest.json`（含 `"partial": true`）仅托管高频更新文件，仓库体积控制在 10 MB 以内：

- **包含**：
  - `scripts/`（全部 `.py` / `.ps1`，排除 `__pycache__` / `.pyc`）
  - `references/`（规则卡、协议、现行制作规范等）
  - `tests/`
  - `SKILL.md`、`安装与依赖.md`、`开启后台自动更新.bat`、`关闭后台自动更新.bat`
  - `assets/小古文模板库/`（`小古文模板素材.pptx`、`组件索引.json`、`模板库.md`、`预览/*.png`）
  - `assets/母版/共用替换页-一页总结示例版.pptx`
- **排除（保留在同事本地完整包中，在线更新不会删除）**：
  - `assets/母版/L1占位母版.pptx`、`L2占位母版.pptx`、`L3占位母版.pptx`
  - `archive/`、`assets/layout-reference/`
  - `sync_config.json`、`.sync_*`、`sync.log`、`__pycache__`

## 日常更新同步流程

修改本机 `classical-ppt-simple` 后，在本目录执行：

```bash
python sync_from_skill.py
```

脚本会检查必需文件、`ast.parse` 语法门禁、同步文件到 `payload/`、生成确定性 `manifest.json`（`partial: true`），并校验整个 `pptsync-deploy` 目录总大小严格小于 10 MB。确认无误后提交并推送到 Git 仓库的 `main` 分支，再触发平台部署。

## 运行时架构与约束

- 纯 Python 3.12 标准库，构建阶段无联网安装（`Dockerfile` 单行指令、`PYTHONDONTWRITEBYTECODE=1`、`USER 65532:65532`、`EXPOSE 8080`）。
- 根文件系统只读：`/app/manifest.json` 与 `/app/payload/` 构建期打入镜像只读提供；运行期唯一可写路径为声明的 `/data` 持久卷（`50 MiB / 10000 inodes`），保存 `/data/clients_status.json`。日志输出至 `stdout`/`stderr`。
- 环境变量：
  - `PORT`（默认 `8080`）
  - `APP_DIR`（默认 `/app`）
  - `DATA_DIR`（默认 `/data`）
  - `SKILL_SYNC_TOKEN`（可选，默认空，无登录免认证访问；如需启用请通过平台密钥配置）
  - `TZ_OFFSET_HOURS`（可选，默认 `8`，看板显示 UTC+8 时间）

## HTTP 接口

- `GET /healthz` / `GET /health`：校验 `/app/manifest.json`、`payload/` 可读性以及 `/data` 可写性，正常返回 `200`，异常返回 `503`。
- `GET /manifest.json`：返回构建期打包的 `manifest.json`（含 `"partial": true`），并记录客户端检查状态（支持 `X-Forwarded-For` / `X-Real-IP`）。
- `GET /files/<rel_path>`：严格路径穿越与白名单校验，仅返回 `manifest.json` 已登记文件并记录下载记录。
- `GET /report`：接收 `auto_update.py` 上报的同步结果并持久化到 `/data/clients_status.json`。
- `GET /` / `GET /clients`：中文同步状态看板（30 秒自动刷新），支持 `?format=json` 与 `GET /clients.json`。

## 平台上线后客户端切换步骤

1. 将本目录作为独立 Git 仓库推送到目标远端的 `main` 分支（确保根目录包含 `awesome.yaml`、`Dockerfile`、`server.py`、`manifest.json`、`payload/`）。
2. 在 Awesome Deploy 平台部署，待上线后记录分配到的真实 HTTPS 域名（如 `https://pptsync.<平台域名>`）。
3. 确认可访问 `https://<真实域名>/healthz` 与 `https://<真实域名>/manifest.json` 后，更新 `.agents/skills/classical-ppt-simple/sync_config.json` 中的 `urls`（可保留原局域网地址作备用，或替换为单一公网 HTTPS 地址）。
4. 运行 `python .agents/skills/classical-ppt-simple/scripts/package_skill.py --zip <输出完整包.zip>` 重新打包分发给同事；已有旧包的同事只需替换 `sync_config.json` 与 `scripts/auto_update.py` 或重装完整包即可。
