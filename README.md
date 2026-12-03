# 差旅报销助手

这是从原网页端移植的移动端 H5。支持七类费用记录、抬头编辑、发票照片保存、分类筛选和按桌面提供的《差旅费用报销表》模板导出 Excel。

## 在线使用

部署到 GitHub Pages 后，用手机浏览器访问页面即可。首次打开需要联网；页面会缓存到手机，之后可离线打开。

## 安卓手机添加到桌面

1. 用 Chrome 打开 GitHub Pages 网址。
2. 点右上角菜单，选择“安装应用”或“添加到主屏幕”。
3. 确认后，从手机桌面打开“差旅报销”。

## 数据和模板

- 报销记录、抬头和发票照片只保存在当前手机的浏览器中，不会上传到 GitHub。
- 导出的文件沿用提供的 Excel 工作簿、表头、样式、合并单元格和发票粘贴区；明细按出差日期汇总，餐补/补贴写在说明栏。
- 导出时，已添加的发票照片会自动嵌入模板下方对应的票据粘贴区，无需再手动插入；照片在应用数据中也会保留。
- 录入页面同时支持拍照和从相册导入；安卓子页面可用手机全面屏返回手势回到主界面。
- 保存一笔后可选“返回今天”“下一天”或“取消”；日期切换后留在当前费用类别继续录入。
- 公开网页仓库只包含清除示例报销数据后的空白模板。

## 本地预览

请用静态服务器打开 `www/` 目录，确保浏览器能使用 IndexedDB 和 Service Worker。直接双击 HTML 文件时，部分浏览器会限制这些能力。

## 原生安卓 APK

在仓库的“Actions”页运行“Build Android APK”，完成后下载 `travel-expense-assistant-apk` 构建文件并解压，即可得到 `app-debug.apk`。在 Android 手机上打开 APK 安装。该包内置应用页面，首次安装后无需先通过 Chrome 添加桌面。

本项目同时保留 Capacitor 配置。构建 APK 需要 Node.js 18+、JDK 17 和 Android SDK：

```bash
npm install
npx cap add android
npx cap sync android
cd android
./gradlew assembleDebug
```

Debug APK 输出于 `android/app/build/outputs/apk/debug/app-debug.apk`。

