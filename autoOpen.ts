import { exec, spawn } from "child_process";
import * as fs from "fs";
import * as path from "path";

import * as os from "os";
export type CadBrand = "ZWCAD" | "AutoCAD" | "GstarCAD";

const CAD_MAP = {
  ZWCAD: { key: "zwcad", label: "中望 CAD", progId: "ZWCAD.Application" },
  AutoCAD: { key: "autocad", label: "AutoCAD", progId: "AutoCAD.Application" },
  GstarCAD: { key: "gstarcad", label: "浩辰 CAD", progId: "GstarCAD.Application" },
};

/**
 * 根据 CAD 程序路径识别品牌
 */
export function detectCadBrand(cadPath: string): CadBrand {
  const pathLower = cadPath.toLowerCase();
  
  if (pathLower.includes("zwcad")) return "ZWCAD";
  if (pathLower.includes("autocad")) return "AutoCAD";
  if (pathLower.includes("gstarcad")) return "GstarCAD";
  
  // 默认返回中望 CAD
  return "ZWCAD";
}
function writeLog(message: string) {
  const logPath = path.join(os.tmpdir(), "cad-debug.log"); // 也可以指定固定目录
  const timestamp = new Date().toLocaleString();
  const logContent = `[${timestamp}] ${message}\n`;
  try {
    fs.appendFileSync(logPath, logContent, "utf8");
  } catch (err) {
    console.error("无法写入日志文件:", err);
  }
}
function validatePaths(
  cadPath?: string,
  dwgPath?: string,
): { valid: boolean; msg: string } {
  if (cadPath !== undefined) {
    const cleanCad = sanitizePath(cadPath);
    const exists = fs.existsSync(cleanCad);
    writeLog(`[CAD校验] 路径: ${cleanCad} | 是否存在: ${exists}`);

    if (!exists) {
      return {
        valid: false,
        msg: `[启动失败]: CAD 程序路径不存在: ${cleanCad}`,
      };
    }
  }

  if (dwgPath !== undefined) {
    const cleanDwg = sanitizePath(dwgPath);
    const exists = fs.existsSync(cleanDwg);

    // 关键日志：记录原始路径、清洗后路径和权限测试
    writeLog(`[DWG校验] 原始输入: ${dwgPath}`);
    writeLog(`[DWG校验] 清洗后: ${cleanDwg}`);
    writeLog(`[DWG校验] 是否存在: ${exists}`);

    if (!exists) {
      // 尝试列出父目录内容，判断是网络断开还是权限问题
      try {
        const parent = path.dirname(cleanDwg);
        if (fs.existsSync(parent)) {
          writeLog(
            `[DWG校验] 父目录存在，内容: ${fs.readdirSync(parent).join(", ")}`,
          );
        } else {
          writeLog(`[DWG校验] 无法访问父目录: ${parent}`);
        }
      } catch (e: any) {
        writeLog(`[DWG校验] 权限检查错误: ${e.message}`);
      }

      return { valid: false, msg: `[路径错误]: 目标图纸不存在: ${cleanDwg}` };
    }
  }
  return { valid: true, msg: "OK" };
}
function sanitizePath(rawPath: string): string {
  if (!rawPath) return "";

  // 1. 统一正斜杠
  let p = rawPath.replace(/\//g, "\\");

  // 2. 检查是否为 UNC 路径 (\\Server\Share)
  const isUNC = p.startsWith("\\\\");

  // 3. 规范化
  p = path.normalize(p);

  // 4. 修复 normalize 可能吃掉 UNC 开头的问题
  if (isUNC && !p.startsWith("\\\\")) {
    // 如果被变成了 \Server\Share，则补回一个 \
    if (p.startsWith("\\")) {
      p = "\\" + p;
    } else {
      p = "\\\\" + p;
    }
  }

  return p;
}
/**
 * 强行定位到具体 DWG 文件的指定坐标
 */
export async function fixedCadLocate(
  brand: CadBrand,
  dwgPath: string,
  x: number,
  y: number,
  zoomHeight: number = 500,
) {
  if (isNaN(x) || isNaN(y)) return "[参数错误]: 坐标值无效";
  const config = CAD_MAP[brand];
  if (!config) return "[错误]: 未定义的 CAD 品牌配置";

  // --- 路径校验 ---
  const check = validatePaths(undefined, dwgPath);
  if (!check.valid) {
    console.error(check.msg);
    return check.msg; // 返回给前端的错误提示
  }

  // 核心：清洗并获取绝对路径
  const absolutePath = path.resolve(sanitizePath(dwgPath));

  // 对于 PowerShell COM 接口，路径中的单反斜杠需要转义成双反斜杠
  // 但 UNC 开头的 \\ 不需要额外变成 \\\\，除非你在构建 PowerShell 字符串字面量
  const psSafePath = absolutePath.replace(/'/g, "''");
  const fileName = path.basename(absolutePath).replace(/'/g, "''");

  const psCommands = `
    $ErrorActionPreference = 'Stop'
    try {
        $cad = [Runtime.InteropServices.Marshal]::GetActiveObject('${config.progId}')
        $targetDoc = $cad.Documents | Where-Object { 
            $_.FullName.ToLower() -eq '${psSafePath.toLowerCase()}' -or $_.Name.ToLower() -eq '${fileName.toLowerCase()}' 
        } | Select-Object -First 1

        if (-not $targetDoc) {
            $targetDoc = $cad.Documents.Open('${psSafePath}')
        }
        $targetDoc.Activate()
        $cmd = [char]27 + [char]27 + "._UCS _W ._ZOOM _C ${x},${y} ${zoomHeight} "
        $targetDoc.SendCommand($cmd)
        Write-Host 'Success'
    } catch {
        Write-Error $_.Exception.Message
        exit 1
    }
  `;

  return executePowerShell(psCommands, "定位成功", "定位失败");
}

/**
 * 智能定位函数：如果文件已打开则直接定位，否则先打开再定位
 */
export async function smartCadNavigate(
  brand: CadBrand,
  cadPath: string,
  dwgPath: string,
  x: number,
  y: number,
  zoomHeight: number = 500,
): Promise<string> {
  const config = CAD_MAP[brand];
  if (!config) return "[错误]: 未定义的 CAD 品牌配置";

  // --- 路径校验 ---
  const check = validatePaths(cadPath, dwgPath);
  if (!check.valid) {
    console.error(check.msg);
    return check.msg;
  }

  const absolutePath = path.resolve(sanitizePath(dwgPath));

  // 第一步：尝试在已打开的 CAD 中定位文件
  writeLog(`[smartCadNavigate] 第一步：尝试在已打开的文件中定位 ${absolutePath}`);
  
  const locateResult = await attemptFixedLocate(
    config.progId,
    absolutePath,
    x,
    y,
    zoomHeight,
  );

  if (locateResult.success) {
    writeLog(`[smartCadNavigate] 成功在已打开的文件中定位`);
    return "[定位成功]: 在已打开的文件中完成定位";
  }

  // 第二步：文件未打开，需要启动 CAD 并定位
  writeLog(`[smartCadNavigate] 第二步：启动 CAD 程序并打开文件`);
  return await professionalCadNavigate(brand, cadPath, dwgPath, x, y, zoomHeight);
}

/**
 * 尝试在已打开的 CAD 中定位（Promise 版本）
 */
function attemptFixedLocate(
  progId: string,
  dwgPath: string,
  x: number,
  y: number,
  zoomHeight: number,
): Promise<{ success: boolean; msg: string }> {
  return new Promise((resolve) => {
    if (isNaN(x) || isNaN(y)) {
      resolve({ success: false, msg: "[参数错误]: 坐标值无效" });
      return;
    }

    const psSafePath = dwgPath.replace(/'/g, "''");
    const fileName = path.basename(dwgPath).replace(/'/g, "''");

    const psCommands = `
      $ErrorActionPreference = 'Stop'
      try {
          $cad = [Runtime.InteropServices.Marshal]::GetActiveObject('${progId}')
          $targetDoc = $cad.Documents | Where-Object { 
              $_.FullName.ToLower() -eq '${psSafePath.toLowerCase()}' -or $_.Name.ToLower() -eq '${fileName.toLowerCase()}' 
          } | Select-Object -First 1

          if (-not $targetDoc) {
              Write-Host 'NOT_FOUND'
              exit 1
          }
          
          $targetDoc.Activate()
          $cmd = [char]27 + [char]27 + "._UCS _W ._ZOOM _C ${x},${y} ${zoomHeight} "
          $targetDoc.SendCommand($cmd)
          Write-Host 'Success'
      } catch {
          Write-Host 'NOT_FOUND'
          exit 1
      }
    `;

    const base64Str = Buffer.from(psCommands, "utf16le").toString("base64");
    exec(
      `powershell -NoProfile -ExecutionPolicy Bypass -EncodedCommand ${base64Str}`,
      { timeout: 5000 },
      (error, stdout) => {
        const output = stdout.trim();
        if (!error && output.includes("Success")) {
          resolve({ success: true, msg: "Success" });
        } else {
          resolve({ success: false, msg: "File not open" });
        }
      },
    );
  });
}

/**
 * 核心逻辑：智能启动并定位
 */
export async function professionalCadNavigate(
  brand: CadBrand,
  cadPath: string,
  dwgPath: string,
  x: number,
  y: number,
  zoomHeight: number = 500,
) {
  const config = CAD_MAP[brand];
  if (!config) return "[错误]: 未定义的 CAD 品牌配置";

  // --- 路径校验：同时校验 CAD 程序和 DWG 文件 ---
  const check = validatePaths(cadPath, dwgPath);
  if (!check.valid) {
    console.error(check.msg);
    return check.msg; // 立即向前端报错
  }

  const safeDwgPath = path.resolve(dwgPath);

  try {
    // 使用 spawn 启动程序，捕获可能的同步错误
    const child = spawn(`"${cadPath}"`, [`"${safeDwgPath}"`, "/nologo"], {
      detached: true,
      stdio: "ignore",
      shell: true,
      windowsVerbatimArguments: true,
    });

    child.on("error", (err) => {
      console.error(`[系统执行错误]: ${err.message}`);
    });

    child.unref();
  } catch (err) {
    return `[权限错误]: 无法启动 CAD 程序，请检查管理员权限。`;
  }

  // --- 异步追击定位 ---
  let attempts = 0;
  const maxAttempts = 15; // 缩短探测次数，提高反馈效率

  const timer = setInterval(() => {
    attempts++;
    runPowerShellLocate(
      config.progId,
      safeDwgPath,
      x,
      y,
      zoomHeight,
      (success) => {
        if (success) {
          clearInterval(timer);
        } else if (attempts >= maxAttempts) {
          clearInterval(timer);
          console.error(
            `[定位超时]: CAD 启动后响应过慢，请手动点击 CAD 窗口。`,
          );
        }
      },
    );
  }, 3000);

  return `[启动中]: 正在尝试唤起 CAD...`;
}

/**
 * 内部函数：通过 PowerShell 操控已打开的 CAD
 */
function runPowerShellLocate(
  progId: string,
  dwgPath: string,
  x: number,
  y: number,
  zoomHeight: number,
  callback: (success: boolean, msg: string) => void,
) {
  const psSafePath = dwgPath.replace(/'/g, "''").toLowerCase();
  const fileName = path.basename(dwgPath).replace(/'/g, "''").toLowerCase();

  const psCommands = `
    try {
        $cad = [Runtime.InteropServices.Marshal]::GetActiveObject('${progId}')
        $targetDoc = $cad.Documents | Where-Object { 
            $_.FullName.ToLower() -eq '${psSafePath}' -or $_.Name.ToLower() -eq '${fileName}' 
        } | Select-Object -First 1
        if ($targetDoc) {
            $targetDoc.Activate()
            $targetDoc.SendCommand([char]27 + [char]27 + "._UCS _W ._ZOOM _C ${x},${y} ${zoomHeight} ")
            Write-Host 'OK'
        } else { exit 1 }
    } catch { exit 1 }
  `;

  const base64Str = Buffer.from(psCommands, "utf16le").toString("base64");
  exec(
    `powershell -NoProfile -ExecutionPolicy Bypass -EncodedCommand ${base64Str}`,
    (error, stdout) => {
      if (!error && stdout.trim() === "OK") {
        callback(true, "OK");
      } else {
        callback(false, "Wait");
      }
    },
  );
}

/**
 * 辅助执行器
 */
function executePowerShell(
  script: string,
  successMsg: string,
  failMsg: string,
): Promise<string> {
  const base64Str = Buffer.from(script, "utf16le").toString("base64");
  return new Promise((resolve) => {
    exec(
      `powershell -NoProfile -ExecutionPolicy Bypass -EncodedCommand ${base64Str}`,
      { timeout: 10000 },
      (error, stdout) => {
        if (error || stdout.includes("PS_ERROR")) {
          writeLog(`[PS执行失败]: ${stdout || error?.message}`);
          resolve(`[${failMsg}]: ${stdout}`);
        }
        if (error) {
          resolve(`[${failMsg}]: CAD 实例未就绪或图纸被独占`);
        } else {
          resolve(`[${successMsg}]`);
        }
      },
    );
  });
}
