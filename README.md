# XIANG-PROJECT
基于 Vite + React 开发的轻量级香料信息查询工具，支持各类香料的名称、用途、香气特点等核心信息。

## 核心功能
- 🔍 香料信息检索：支持关键词模糊查询，快速匹配目标香料的详细信息

- 🎨 卡片化展示：以可视化卡片形式呈现香料信息，包含名称、香气、标签等核心维度


## 技术栈
- 前端框架：React（18+）

- 构建工具：Vite（4+）

- 运行环境：Node.js 16+

## 快速开始
### 环境准备
确保本地已安装 Node.js（版本 16.x 及以上），可通过以下命令验证：
```bash
node -v # 输出 v16.x 及以上版本即可
npm -v
```

### 克隆项目
```bash
git clone <项目仓库地址>
cd xiang-project
```
### 安装依赖

```bash
npm install
```

### 启动开发服务
```bash
npm run dev
```

启动成功后，终端会输出本地访问地址（http://localhost:5173），打开浏览器访问该地址即可使用。

## 目录结构说明

```plantext
XIANG-PROJECT
├── public/               
│   ├── spice.xlsx        # 核心数据源：香料信息Excel文件
│   └── assets/           # 图片/图标等
├── src/                 
│   ├── components/       # 组件
│   │   ├── SpiceCard.jsx # 香料信息展示卡片组件
│   │   ├── SearchBar.jsx # 搜索框组件
│   │   ├── Navbar.jsx    # 顶部导航栏组件
│   │   └── Footer.jsx    # 页脚组件
│   ├── styles/           # 样式文件
│   │   ├── global.css    # 全局样式
│   │   └── component.css # 组件专属样式
│   ├── utils/            # 工具函数
│   │   └── excelParser.js # Excel数据解析
│   ├── App.jsx          # 页面路由/核心逻辑
│   └── main.jsx          # 项目入口
├── .gitignore            
├── package.json          
└── vite.config.js       
```

