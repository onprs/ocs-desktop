import { BrowserWindow, app, dialog } from 'electron';
import path from 'path';
import AdmZip from 'adm-zip';
import { Logger } from '../logger';
import xlsx from 'xlsx';

const taskLogger = Logger('task');

export async function task(name: string, func: any) {
	const time = Date.now();
	const res = await func();
	taskLogger.info(name, ' 耗时:', Date.now() - time);
	return res;
}

/**
 * 压缩文件
 */

export function zip(input: string, output: string) {
	return new Promise<void>((resolve, reject) => {
		const zip = new AdmZip();
		zip.addLocalFile(input, './');
		zip.writeZip(output, (err: any) => {
			if (err) {
				reject(err);
			} else {
				resolve();
			}
		});
	});
}

// moveDirWithRetry / unzip 已抽离至 electron-free 的 ./unzip（worker 纯 Node 进程共用），此处再导出保持兼容
export { moveDirWithRetry, unzip } from './unzip';

export function getProjectPath() {
	/** 这里多退出一层是因为打包后是运行在 ./lib 下面的 */
	return app.isPackaged ? app.getAppPath() : path.resolve('./');
}

/**
 * 是否 electron-vite dev 开发模式（pnpm dev）。
 * dev 下不能 relaunch + quit：quit 会让 electron-vite 判定应用退出并杀死整个 dev 进程
 * （dev server 随之停止），relaunch 拉起的新实例加载已失效的 dev server 地址，
 * 表现为白屏僵尸窗口（见 init.chrome.ts 的同型处理）。
 */
export function isDevMode() {
	return !app.isPackaged && !!process.env.ELECTRON_RENDERER_URL;
}

/**
 * 导出excel
 */
export function exportExcel(excel: { sheetName: string; list: any[] }[], filename: string) {
	dialog
		.showSaveDialog({
			title: '导出Excel',
			defaultPath: filename
		})
		.then(({ canceled, filePath }) => {
			if (!canceled && filePath) {
				const book = xlsx.utils.book_new();
				for (const item of excel) {
					xlsx.utils.book_append_sheet(book, xlsx.utils.json_to_sheet(item.list), item.sheetName);
				}
				xlsx.writeFile(book, filePath);
			}
		});
}

export function moveWindowToTop() {
	const win = BrowserWindow.getAllWindows()[0];
	// 置顶应用
	const onTop = win.isAlwaysOnTop();
	win.setAlwaysOnTop(true);
	win.setAlwaysOnTop(onTop);
	return win;
}

export function getCurrentWebContents() {
	// 窗口全灭（如退出流程中 worker exit 晚于窗口销毁）时 [0] 为 undefined，
	// 直接访问 .webContents 会抛 TypeError；sendToRenderer 容忍 undefined
	return BrowserWindow.getAllWindows()[0]?.webContents;
}

export function sleep(ms: number) {
	return new Promise((resolve) => {
		setTimeout(() => {
			resolve(true);
		}, ms);
	});
}
