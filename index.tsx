#!/usr/bin/env node
import React, { useState, useEffect, useMemo } from "react";
import { render, Text, Box, useInput, useApp } from "ink";
import TextInput from "ink-text-input";
import SelectInput from "ink-select-input";
import Spinner from "ink-spinner";
import clipboard from "clipboardy";
import gradient from "gradient-string";
import fs from "fs/promises";
import path from "path";
import iconv from "iconv-lite";
import { smartCadNavigate, detectCadBrand } from "./autoOpen";
import os from "os";
// --- Types ---
interface CadConfig {
  key: string;
  label: string;
  progId: string;
}

interface DataItem {
  id: string;
  part: string;
  product: string;
  path: string;
  locationCommand: string;
}

interface FileEntry {
  name: string;
  modified: string;
  type: string;
  size: string;
  readonly: boolean;
  editor: string;
  path: string;
}

interface Config {
  cadPath: string;
  themeColor: string;
  name: string;
}

// --- Constants ---
const DRAWINGS_DATA_FILE = "drawings_data.json";
const CAD_MAP: CadConfig[] = [
  { key: "zwcad", label: "中望 CAD", progId: "ZWCAD.Application" },
  { key: "autocad", label: "AutoCAD", progId: "AutoCAD.Application" },
  { key: "gstarcad", label: "浩辰 CAD", progId: "GstarCAD.Application" },
];

const parseLocationCommand = (cmd: string): { x: number; y: number } | null => {
  if (!cmd) return null;
  const match = cmd.match(/([\d.-]+)[,\s]+([\d.-]+)/);
  if (match) {
    return {
      x: parseFloat(match[1] as string),
      y: parseFloat(match[2] as string),
    };
  }
  return null;
};

const DEFAULT_CONFIG: Config = {
  cadPath: "D:\\CAD2026中望\\Zwcadm\\ZwcadmStart.exe",
  themeColor: "cyan",
  name: "",
};

const PAGE_SIZE = 15;
const COL_WIDTHS = {
  id: 24,
  part: 12,
  product: 24,
  path: 30,
  locationCommand: 30,
};
const FILE_COL_WIDTHS = {
  name: 28,
  modified: 18,
  type: 10,
  size: 10,
  readonly: 8,
  editor: 14,
};
const CONTROL_DIR_NAME = "🚀 点击这里操作图纸";
const MODES = [
  { pref: "📝 编辑", ro: false },
  { pref: "🔍 只读", ro: true },
];
let ctrlLock = false;
// --- Custom Hooks ---
const useKeyboardHandler = (
  focusIndex: number,
  setFocusIndex: React.Dispatch<React.SetStateAction<number>>,
  isInitMode: boolean,
  setIsInitMode: (value: boolean) => void,
  initLoading: boolean,
  runInitLogic: () => void,
  toggleFileList: () => void,
  nextPage: () => void,
  prevPage: () => void,
  copyLocationCommand: () => void,
  refreshData: () => void,
  setStatusMsg: (msg: string) => void,
  exit: () => void,
  clearInput: () => void,
) => {
  useInput((input, key) => {
    // Handle Escape
    if (key.escape) {
      if (isInitMode) {
        setIsInitMode(false);
        setStatusMsg("");
      } else {
        exit();
        process.nextTick(() => process.exit(0));
      }
      return;
    }

    // Handle commands
    if (input === "i" && !initLoading) {
      runInitLogic();
      return;
    }
    // Only toggle file list when focus is not inside a text input field.
    if (input === "f" && !key.ctrl && focusIndex > 1) {
      toggleFileList();
      return;
    }

    if (key.ctrl && input === "l" && focusIndex === 0) {
      clearInput();
      return;
    }
    if (input === "l" && focusIndex === 3) {
      copyLocationCommand();
      return;
    }

    if ((input === "n" || input === "N") && focusIndex > 1) {
      nextPage();
      return;
    }

    if ((input === "p" || input === "P") && focusIndex > 1) {
      prevPage();
      return;
    }

    if (input === "r" || input === "R") {
      refreshData();
      return;
    }

    // Handle navigation
    if (focusIndex < 3) {
      if (key.downArrow || key.tab) setFocusIndex((prev) => prev + 1);
      if (key.upArrow && focusIndex > 0) setFocusIndex((prev) => prev - 1);
    } else {
      if (key.tab) setFocusIndex(0);
    }
  });
};

const useInitLogic = (
  config: Config | null,
  setInitLoading: (value: boolean) => void,
  setStatusMsg: (msg: string) => void,
) => {
  const runInitLogic = async () => {
    if (!config) return;

    setInitLoading(true);
    setStatusMsg("正在识别 CAD 并生成脚本...");

    try {
      // A. 识别 CAD
      const pathLower = config.cadPath.toLowerCase();
      const matchedCad =
        CAD_MAP.find((c) => pathLower.includes(c.key)) || CAD_MAP[0];
      const PROG_ID = matchedCad!.progId;

      // B. 目录准备
      const currentDir = process.cwd();
      const controlDirPath = path.join(currentDir, CONTROL_DIR_NAME);

      const editDir = path.join(controlDirPath, "📝 编辑");
      const readDir = path.join(controlDirPath, "🔍 只读");

      await fs.mkdir(editDir, { recursive: true });
      await fs.mkdir(readDir, { recursive: true });

      // C. 获取 DWG 文件
      const files = await fs.readdir(currentDir);
      const dwgFiles = files.filter(
        (f) => path.extname(f).toLowerCase() === ".dwg",
      );

      for (const file of dwgFiles) {
        const fullPath = path.resolve(currentDir, file);
        const fileNameNoExt = path.parse(file).name;

        const generateB64 = (isRO: boolean) => {
          const psSafePath = fullPath.replace(/'/g, "''");
          const psScript = `
$ErrorActionPreference = 'Stop'
try { $cad = [Runtime.InteropServices.Marshal]::GetActiveObject('${PROG_ID}') } 
catch { $cad = New-Object -ComObject '${PROG_ID}' }
$cad.Visible = $true
$targetDoc = $cad.Documents | Where-Object { $_.FullName.ToLower() -eq '${psSafePath.toLowerCase()}' } | Select-Object -First 1
if (-not $targetDoc) { $targetDoc = $cad.Documents.Open('${psSafePath}', ${isRO ? "$true" : "$false"}) }
$targetDoc.Activate()
`;
          return Buffer.from(psScript, "utf16le").toString("base64");
        };

        // 📝 编辑模式
        const editContent = `@echo off\npowershell -NoProfile -ExecutionPolicy Bypass -EncodedCommand ${generateB64(
          false,
        )}\nexit`;
        await fs.writeFile(
          path.join(editDir, `${fileNameNoExt}.bat`),
          editContent,
        );

        // 🔍 只读模式
        const readContent = `@echo off\npowershell -NoProfile -ExecutionPolicy Bypass -EncodedCommand ${generateB64(
          true,
        )}\nexit`;
        await fs.writeFile(
          path.join(readDir, `${fileNameNoExt}.bat`),
          readContent,
        );
      }

      setStatusMsg(`✅ 成功！识别到: ${matchedCad!.label}，脚本已生成`);
    } catch (err: any) {
      setStatusMsg(`❌ 出错: ${err.message}`);
    } finally {
      setInitLoading(false);
      setTimeout(() => setStatusMsg(""), 4000);
    }
  };

  return runInitLogic;
};

const useSearch = (data: DataItem[], idQuery: string, partQuery: string) => {
  return useMemo(
    () =>
      data.filter(
        (item: DataItem) =>
          item.id.toLowerCase().includes(idQuery.toLowerCase()) &&
          item.part.toLowerCase().includes(partQuery.toLowerCase()),
      ),
    [data, idQuery, partQuery],
  );
};

const parseDrawingsData = (raw: unknown): DataItem[] => {
  if (!Array.isArray(raw)) return [];

  return raw.flatMap((entry) => {
    if (!entry || typeof entry !== "object" || Array.isArray(entry)) return [];
    const record = entry as { filePath?: string; list?: unknown };
    if (!record.filePath || !Array.isArray(record.list)) return [];

    return record.list.flatMap((item) => {
      if (!item || typeof item !== "object" || Array.isArray(item)) return [];
      const detail = item as Record<string, unknown>;
      return [
        {
          id: String(detail.pictureNo || detail.pictureNo || ""),
          part: String(detail.materialCode || ""),
          product: String(detail.productCode || ""),
          path: String(record.filePath),
          locationCommand: String(detail.locationCommand || ""),
        },
      ];
    });
  });
};

const loadDrawingsData = async (): Promise<DataItem[]> => {
  const dataPath = path.resolve(process.cwd(), DRAWINGS_DATA_FILE);
  try {
    const rawBuffer = await fs.readFile(dataPath);
    const rawText = iconv.decode(rawBuffer, "gb2312");
    return parseDrawingsData(JSON.parse(rawText));
  } catch {
    return [];
  }
};

const formatBytes = (bytes: number) => {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 ** 2) return `${(bytes / 1024).toFixed(1)} KB`;
  if (bytes < 1024 ** 3) return `${(bytes / 1024 ** 2).toFixed(1)} MB`;
  return `${(bytes / 1024 ** 3).toFixed(1)} GB`;
};

const truncateText = (text: string, maxLength: number) => {
  if (!text) return text;

  // 计算字符串的显示宽度（中文字符算2个宽度）
  const getDisplayWidth = (str: string) => {
    let width = 0;
    for (const char of str) {
      // 中文字符和全角字符算2个宽度，其他算1个
      width += /[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]/.test(char) ? 2 : 1;
    }
    return width;
  };

  if (getDisplayWidth(text) <= maxLength) return text;

  let result = "";
  let currentWidth = 0;

  for (const char of text) {
    const charWidth = /[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]/.test(char)
      ? 2
      : 1;
    if (currentWidth + charWidth > maxLength - 1) break; // 预留1个字符给省略号
    result += char;
    currentWidth += charWidth;
  }

  return result + "…";
};

const getFileType = (name: string, isDirectory: boolean) => {
  if (isDirectory) return "目录";
  const ext = path.extname(name).slice(1).toUpperCase();
  return ext || "文件";
};

async function getEditorName(filePath: string): Promise<string> {
  const dwlPath = filePath.replace(/\.dwg$/i, ".dwl");
  
  try {
    const buffer = await fs.readFile(dwlPath);
    // 使用 utf8 读取并按行分割
    const content = buffer.toString('utf8');
    const lines = content.split(/[\r\n]+/).map(l => l.trim()).filter(l => l.length > 0);

    /**
     * .dwl 文件结构通常是：
     * 第一行：用户名 (Username)
     * 第二行：机器名 (ComputerName)
     * 第三行：时间戳 (Date/Time)
     */
    if (lines.length >= 2) {
      const username = lines[0];
      const computer = lines[1];
      
      // 返回 机器名 (或者是 机器名-用户名)
      //加载配置文件,读取配置文件中的name字段,如果name字段存在则返回 机器名-用户名,如果name字段不存在则返回 机器名
      const config = await loadAllConfigs();
      console.log('读取到的配置',config[computer?.toLowerCase() as any]);
      let target = config[computer?.toLowerCase() as any]
      if (target) {
        return target.name ? `${computer}-${target.name}` : computer!;
      }
      return computer!; 
    }

    return "占用中";
  } catch {
    // 文件不存在说明没人打开
    return "";
  }
}

const isFileLocked = async (filePath: string): Promise<boolean> => {
  try {
    const handle = await fs.open(filePath, "r+");
    await handle.close();
    return false;
  } catch (err: any) {
    return (
      err?.code === "EACCES" || err?.code === "EBUSY" || err?.code === "EPERM"
    );
  }
};

// --- 2. 核心辅助函数 ---
async function loadConfig(): Promise<Config | null> {
  // 👉 更可靠获取用户名
  const userName = os.hostname();

  const userConfigDir = path.join(process.cwd(), ".cad-cli");
  const configPath = path.join(userConfigDir, "config.json");

  try {
    await fs.mkdir(userConfigDir, { recursive: true });

    const rawData = await fs.readFile(configPath, "utf-8");
    const allConfig = JSON.parse(rawData);

    // 👉 取当前用户配置
    if (allConfig[userName]) {
      return { ...DEFAULT_CONFIG, ...allConfig[userName] };
    }
      // 没找到当前用户 写入默认json
    saveConfig({...DEFAULT_CONFIG, name: userName});
    return null;
  } catch {
    // 没找到当前用户 写入默认json
    saveConfig({...DEFAULT_CONFIG, name: userName});
    return null;
  }
}
//获取当前配置文件中所有用户的配置
async function loadAllConfigs(): Promise<Record<string, Config>> {
  const userConfigDir = path.join(process.cwd(), ".cad-cli");
  const configPath = path.join(userConfigDir, "config.json");
  try {
    const rawData = await fs.readFile(configPath, "utf-8");
    const allConfig = JSON.parse(rawData);
    return allConfig;
  } catch {
    return {};
  }
}
async function saveConfig(config: Config): Promise<void> {
  const userName = os.hostname(); // 或者 os.userInfo().username 获取当前用户名

  const userConfigDir = path.join(process.cwd(), ".cad-cli");
  const configPath = path.join(userConfigDir, "config.json");

  await fs.mkdir(userConfigDir, { recursive: true });

  let allConfig: Record<string, Config> = {};

  try {
    const raw = await fs.readFile(configPath, "utf-8");
    allConfig = JSON.parse(raw);
  } catch {
    // 文件不存在就新建
  }

  // 👉 写入当前用户配置
  allConfig[userName] = config;

  await fs.writeFile(configPath, JSON.stringify(allConfig, null, 2));
}

const TableManager = () => {
  const { exit } = useApp();
  const [config, setConfig] = useState<Config | null>(null);
  const [loading, setLoading] = useState(true);
  const [initLoading, setInitLoading] = useState(false); // Init命令专用加载状态

  const [idQuery, setIdQuery] = useState("");
  const [partQuery, setPartQuery] = useState("");
  const [focusIndex, setFocusIndex] = useState(0);
  const [statusMsg, setStatusMsg] = useState("");
  const [isInitMode, setIsInitMode] = useState(false);
  const [dataSource, setDataSource] = useState<DataItem[]>([]);
  const [currentPage, setCurrentPage] = useState(0);
  const [currentFilePage, setCurrentFilePage] = useState(0);
  const [isOpening, setIsOpening] = useState(false);

  const refreshData = async () => {
    setLoading(true);
    setStatusMsg("🔄 正在刷新...");
    try {
      const drawings = await loadDrawingsData();
      setDataSource(drawings);
      setCurrentPage(0);
      setStatusMsg("✅ 刷新成功");
      setTimeout(() => setStatusMsg(""), 2000);
    } catch (err: any) {
      setStatusMsg(`❌ 刷新失败: ${err.message}`);
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    const loadAll = async () => {
      const [cfg, drawings] = await Promise.all([
        loadConfig(),
        loadDrawingsData(),
      ]);
      setConfig(cfg);
      setDataSource(drawings);
      setCurrentPage(0);
      setCurrentFilePage(0);
      setLoading(false);
    };

    loadAll();
  }, []);

  const [showFiles, setShowFiles] = useState(false);
  const [folderFiles, setFolderFiles] = useState<FileEntry[]>([]);
  const [filesLoading, setFilesLoading] = useState(false);

  const runInitLogic = useInitLogic(config, setInitLoading, setStatusMsg);

  const loadFolderFiles = async () => {
    
    setFilesLoading(true);
    try {
      const currentDir = process.cwd();
      const names = await fs.readdir(currentDir);
      const dwgNames = names.filter(
        (name) => path.extname(name).toLowerCase() === ".dwg",
      );
      const entries: FileEntry[] = await Promise.all(
        dwgNames.map(async (name) => {
          const fullPath = path.join(currentDir, name);
          const stats = await fs.stat(fullPath);
          const locked = await isFileLocked(fullPath);

          return {
            name,
            modified: new Intl.DateTimeFormat("zh-CN", {
              year: "numeric",
              month: "2-digit",
              day: "2-digit",
              hour: "2-digit",
              minute: "2-digit",
            }).format(stats.mtime),
            type: getFileType(name, stats.isDirectory()),
            size: stats.isDirectory() ? "-" : formatBytes(stats.size),
            readonly: locked,
            editor: locked ? await getEditorName(fullPath) : "",
            path: fullPath,
          };
        }),
      );
      setFolderFiles(entries);
    } catch (err: any) {
      setStatusMsg(`❌ 文件列表加载失败: ${err.message}`);
    } finally {
      setFilesLoading(false);
    }
  };

  const toggleFileList = () => {
    setShowFiles((prev) => !prev);
    if (!showFiles) {
      setCurrentFilePage(0);
      loadFolderFiles();
    }
  };

  const nextPage = () => {
    if (showFiles) {
      const max = Math.ceil(folderFiles.length / PAGE_SIZE) - 1;
      setCurrentFilePage((prev) => Math.min(prev + 1, max));
    } else {
      const max = Math.ceil(filtered.length / PAGE_SIZE) - 1;
      setCurrentPage((prev) => Math.min(prev + 1, max));
    }
  };

  const prevPage = () => {
    if (showFiles) {
      setCurrentFilePage((prev) => Math.max(prev - 1, 0));
    } else {
      setCurrentPage((prev) => Math.max(prev - 1, 0));
    }
  };

  const copyLocationCommand = () => {
    if (focusIndex === 3 && pagedFiltered.length > 0) {
      const item = pagedFiltered[0]; // 复制当前页面第一个项的定位命令
      if (item && item.locationCommand) {
        clipboard.writeSync(item.locationCommand);
        setStatusMsg(`✨ 已复制定位命令: ${item.locationCommand}`);
        setTimeout(() => setStatusMsg(""), 2000);
      }
    }
  };

  useKeyboardHandler(
    focusIndex,
    setFocusIndex,
    isInitMode,
    setIsInitMode,
    initLoading,
    runInitLogic,
    toggleFileList,
    nextPage,
    prevPage,
    copyLocationCommand,
    refreshData,
    setStatusMsg,
    exit,
    clearInput,
  );
  function clearInput() {
    setIdQuery("");
    setPartQuery("");
  }
  const filtered = useSearch(dataSource, idQuery, partQuery);
  const pagedFiltered = filtered.slice(
    currentPage * PAGE_SIZE,
    (currentPage + 1) * PAGE_SIZE,
  );
  const totalPageCount = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE));
  const pagedFolderFiles = folderFiles.slice(
    currentFilePage * PAGE_SIZE,
    (currentFilePage + 1) * PAGE_SIZE,
  );
  const fileTotalPageCount = Math.max(
    1,
    Math.ceil(folderFiles.length / PAGE_SIZE),
  );

  if (loading)
    return (
      <Box flexDirection="column" alignItems="center" padding={2}>
        <Spinner type="dots" />
        <Text color="yellow">🚀 正在加载配置...</Text>
      </Box>
    );
  if (!config?.cadPath) {
    return (
      <Box justifyContent="center" marginTop={1}>
        <Text color="red" bold>
          ⚠️ CAD 路径未配置！请编辑配置文件后重试。配置文件在目录下的 .cad-cli/config.json
        </Text>
      </Box>
    );
  }

  return (
    <Box
      flexDirection="column"
      padding={1}
      borderStyle="double"
      borderColor="cyan"
    >
      <Box justifyContent="center" marginBottom={1}>
        <Text>{gradient.rainbow("📂 图纸管理系统 CLI v2.0")}</Text>
      </Box>
      {/* <Box justifyContent="space-between" marginBottom={1}>
        <Text color="gray">CAD 路径: {config!.cadPath}</Text>
      </Box> */}
      <Box
        borderStyle="single"
        borderColor="blue"
        padding={1}
        marginBottom={0}
        flexDirection="row"
      >
        <Box width={20} justifyContent="center">
          <Text bold color="blue">
            🔍 搜索条件
          </Text>
        </Box>

        <Box flexDirection="column" flexGrow={1}>
          <Box marginBottom={1}>
            <Box width={18}>
              <Text color={focusIndex === 0 ? "green" : "white"}>
                {focusIndex === 0 ? "▶ " : "  "}图号:{" "}
              </Text>
            </Box>
            <TextInput
              value={idQuery}
              onChange={(value) => {
                if (value !== "i") {
                  setIdQuery(value);
                }
                // 判断是否为粘贴操作（快速输入通常不会触发 onChange 多次）
                if (value.length - idQuery.length > 1) {
                  //判断是否找到了数据
                  const found = dataSource.some(
                    (item) => item.id.toLowerCase() === value.toLowerCase(),
                  );
                  if (found) {
                    setStatusMsg(`🔍 已找到图号: ${value}，正在定位...`);
                    setFocusIndex(3); // 直接切换到结果列表
                    setTimeout(() => setStatusMsg(""), 2000);
                  } else {
                    setStatusMsg(`❌ 未找到图号: ${value}`);
                    setTimeout(() => setStatusMsg(""), 2000);
                  }
                }
              }}
              focus={focusIndex === 0}
            />
          </Box>
          <Box>
            <Box width={18}>
              <Text color={focusIndex === 1 ? "green" : "white"}>
                {focusIndex === 1 ? "▶ " : "  "}物料编码:{" "}
              </Text>
            </Box>
            <TextInput
              value={partQuery}
              onChange={(value) => {
                if (value.length - partQuery.length > 1) {
                  const found = dataSource.some(
                    (item) => item.part.toLowerCase() === value.toLowerCase(),
                  );
                  if (found) {
                    setStatusMsg(`🔍 已找到物料编码: ${value}，正在定位...`);
                    setFocusIndex(3);
                    setTimeout(() => setStatusMsg(""), 2000);
                  } else {
                    setStatusMsg(`❌ 未找到物料编码: ${value}`);
                    setTimeout(() => setStatusMsg(""), 2000);
                  }
                }
              }}
              focus={focusIndex === 1}
            />
          </Box>
        </Box>
      </Box>

      {showFiles ? (
        <>
          <Box backgroundColor="blue" paddingX={1}>
            <Box width={FILE_COL_WIDTHS.name}>
              <Text bold color="white">
                文件名
              </Text>
            </Box>
            <Box width={FILE_COL_WIDTHS.modified}>
              <Text bold color="white">
                修改日期
              </Text>
            </Box>
            <Box width={FILE_COL_WIDTHS.type}>
              <Text bold color="white">
                类型
              </Text>
            </Box>
            <Box width={FILE_COL_WIDTHS.size}>
              <Text bold color="white">
                大小
              </Text>
            </Box>
            <Box width={FILE_COL_WIDTHS.readonly}>
              <Text bold color="white">
                只读
              </Text>
            </Box>
            <Box width={FILE_COL_WIDTHS.editor}>
              <Text bold color="white">
                当前编辑人
              </Text>
            </Box>
          </Box>
          <Box
            flexDirection="column"
            borderStyle="single"
            borderColor="gray"
            borderTop={false}
            paddingX={1}
          >
            {filesLoading ? (
              <Box paddingY={1} alignItems="center">
                <Spinner type="dots" />
                <Text color="yellow"> 加载当前文件夹...</Text>
              </Box>
            ) : pagedFolderFiles.length > 0 ? (
              pagedFolderFiles.map((file) => (
                <Box key={file.path}>
                  <Box width={FILE_COL_WIDTHS.name}>
                    <Text>
                      {file.readonly ? "🔒 " : "  "}
                      {truncateText(file.name, FILE_COL_WIDTHS.name - 2)}
                    </Text>
                  </Box>
                  <Box width={FILE_COL_WIDTHS.modified}>
                    <Text>
                      {truncateText(file.modified, FILE_COL_WIDTHS.modified)}
                    </Text>
                  </Box>
                  <Box width={FILE_COL_WIDTHS.type}>
                    <Text>{truncateText(file.type, FILE_COL_WIDTHS.type)}</Text>
                  </Box>
                  <Box width={FILE_COL_WIDTHS.size}>
                    <Text>{truncateText(file.size, FILE_COL_WIDTHS.size)}</Text>
                  </Box>
                  <Box width={FILE_COL_WIDTHS.readonly}>
                    <Text>{file.readonly ? "是" : "否"}</Text>
                  </Box>
                  <Box width={FILE_COL_WIDTHS.editor}>
                    <Text>
                      {truncateText(file.editor, FILE_COL_WIDTHS.editor)}
                    </Text>
                  </Box>
                </Box>
              ))
            ) : (
              <Box paddingY={2} alignItems="center">
                <Text color="red">📁 当前目录没有文件</Text>
              </Box>
            )}
          </Box>
        </>
      ) : (
        <>
          {/* 表头 */}
          <Box backgroundColor="blue" paddingX={1}>
            <Box width={COL_WIDTHS.id}>
              <Text bold color="white">
                图号
              </Text>
            </Box>
            <Box width={COL_WIDTHS.part}>
              <Text bold color="white">
                物料编码
              </Text>
            </Box>
            <Box width={COL_WIDTHS.product}>
              <Text bold color="white">
                文件名
              </Text>
            </Box>
            <Box width={COL_WIDTHS.locationCommand}>
              <Text bold color="white">
                定位命令
              </Text>
            </Box>
          </Box>

          {/* 内容区 */}
          <Box
            flexDirection="column"
            borderStyle="single"
            borderColor={focusIndex === 3 ? "green" : "gray"}
            borderTop={false}
            paddingX={1}
          >
            {pagedFiltered.length > 0 ? (
              <SelectInput
                items={pagedFiltered.map((item: DataItem, idx: number) => ({
                  label: `${truncateText(item.id, COL_WIDTHS.id)}  ${truncateText(item.part, COL_WIDTHS.part)}  ${truncateText(path.basename(item.path), COL_WIDTHS.product)}  ${truncateText(item.locationCommand, COL_WIDTHS.locationCommand)}`,
                  value: String(idx),
                }))}
                onSelect={(selected) => {
                  const idx = Number(selected.value);
                  const item = pagedFiltered[idx];

                  if (item && config && !isOpening) {
                    setIsOpening(true);
                    setStatusMsg("⏳ 正在打开文件...");

                    const coords = parseLocationCommand(item.locationCommand);
                    const x = coords?.x ?? 0;
                    const y = coords?.y ?? 0;
                    const cadBrand = detectCadBrand(config.cadPath);

                    smartCadNavigate(
                      cadBrand,
                      config.cadPath,
                      item.path,
                      x,
                      y,
                      500,
                    )
                      .then((result) => {
                        setStatusMsg(`✅ ${result}`);
                        setIsOpening(false);
                        setTimeout(() => setStatusMsg(""), 3000);
                      })
                      .catch((err: any) => {
                        setStatusMsg(`❌ 打开失败: ${err.message}`);
                        setIsOpening(false);
                        setTimeout(() => setStatusMsg(""), 3000);
                      });
                  }
                }}
                isFocused={focusIndex === 3}
              />
            ) : (
              <Box paddingY={2} alignItems="center">
                <Text color="red">🔍 无匹配结果</Text>
              </Box>
            )}
          </Box>
        </>
      )}

      {/* 状态消息 */}
      {statusMsg && (
        <Box
          marginTop={1}
          paddingX={1}
          backgroundColor={
            statusMsg.includes("✅")
              ? "green"
              : statusMsg.includes("❌")
                ? "red"
                : "cyan"
          }
        >
          <Text color="white" bold>
            {statusMsg}
          </Text>
        </Box>
      )}

      <Box justifyContent="space-between" marginTop={1}>
        <Text color="gray">[n/p] 页切换 [f] 切换文件列表[l] 复制定位命令</Text>
        <Text color="gray">
          {showFiles
            ? `📁 当前文件夹 (${folderFiles.length} 项)`
            : `📋 图纸列表 (${filtered.length} 项)`}{" "}
          · 第 {showFiles ? currentFilePage + 1 : currentPage + 1} /{" "}
          {showFiles ? fileTotalPageCount : totalPageCount} 页
        </Text>
      </Box>

      {/* 页脚 */}
      <Box marginTop={1} justifyContent="space-between">
        <Text color="gray">
          [i] 初始化脚本 [r] 刷新 [Tab] 切换焦点 [↑↓] 导航 [Esc] 退出
        </Text>
      </Box>
      {isOpening && (
        <Box marginTop={1}>
          <Spinner type="dots" />
          <Text color="cyan"> 正在启动 CAD...</Text>
        </Box>
      )}
    </Box>
  );
};

render(<TableManager />);
