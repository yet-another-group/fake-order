# Fake-orders

## 介绍

用于假单的自动处理生成

## 使用说明（TODO）

点进文件夹后，进入dist文件，运行里面的.exe就行

## 注意事项

有些班级或班级编号不一定识别的出来或识别错误，是因为代码里没有填，可以自行去修改，用的是py编写的，去更改 `data/class_mapping.json` 就行。

Ciallo(∠・ω< )⌒☆

## 留给后来者的话

加油吧，学弟or学妹，学习不局限于书本，在大学想学到真本领，都得靠自己去学，兴趣是让你前行的你最大的动力。————DH 第11任 软件组负责人

## 开发流程

前提条件：

- 有 [uv](https://docs.astral.sh/uv/getting-started/installation/)
- 有 [git](https://git-scm.com/install/windows)
- 是 Windows

1. fork 仓库
2. 克隆仓库
   ```bash
   git clong https://github.com/yet-another-group/fake-order # 克隆项目，不会就去学 https://www.bilibili.com/video/BV1r3411F7kn/
   cd fake-order
   git checkout -b "<新分支名>"
   uv sync # 同步依赖
   ```
3. 修改代码
4. 提交代码
5. 新建 PR
