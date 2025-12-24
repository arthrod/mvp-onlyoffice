'use client';

import { useEffect, useRef, useState } from 'react';
import jsPreviewExcel from '@js-preview/excel';
import '@js-preview/excel/lib/index.css';
import ExcelJS from 'exceljs';
import { processOnlyOfficeBuffer } from '../utils';

// CSV 转 Excel 的工具函数
async function convertCsvToExcel(csvText: string): Promise<ArrayBuffer> {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet('Sheet1');
  
  const lines = csvText.split(/\r?\n/).filter(line => line.trim() !== '');
  
  lines.forEach((line) => {
    const cells = parseCsvLine(line);
    worksheet.addRow(cells);
  });
  
  return await workbook.xlsx.writeBuffer();
}

// 解析单行 CSV（处理引号、转义等）
function parseCsvLine(line: string): string[] {
  const cells: string[] = [];
  let currentCell = '';
  let inQuotes = false;
  
  for (let i = 0; i < line.length; i++) {
    const char = line[i];
    const nextChar = line[i + 1];
    
    if (char === '"') {
      if (inQuotes && nextChar === '"') {
        currentCell += '"';
        i++;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (char === ',' && !inQuotes) {
      cells.push(currentCell);
      currentCell = '';
    } else {
      currentCell += char;
    }
  }
  
  cells.push(currentCell);
  return cells;
}

// 检查是否为 CSV 文件
function isCsvFile(fileUrl: string | Blob | ArrayBuffer, contentType?: string | null): boolean {
  if (typeof fileUrl === 'string') {
    return fileUrl.toLowerCase().endsWith('.csv');
  }
  
  if (fileUrl instanceof Blob) {
    return fileUrl.type === 'text/csv' || 
           fileUrl.type === 'text/comma-separated-values' ||
           (fileUrl instanceof File && fileUrl.name.toLowerCase().endsWith('.csv'));
  }
  
  if (contentType) {
    return contentType.includes('text/csv') || 
           contentType.includes('text/comma-separated-values');
  }
  
  return false;
}

export interface ExcelPreviewProps {
  type: 'url' | 'arraybuffer';
  data: string | ArrayBuffer;
  options?: Record<string, any>;
  requestOptions?: RequestInit; // 如果 type 为 "url"，组件内部会通过 window.fetch 进行请求，对应 window.fetch 的请求参数
  fileExtension?: string; // 文件扩展名，用于处理 CSV 等特殊格式
  onError?: (error: any) => void;
  onRendered?: () => void;
}

export default function ExcelPreview({
  type,
  data,
  options = {},
  requestOptions,
  fileExtension,
  onError,
  onRendered,
}: ExcelPreviewProps) {
  const containerRef = useRef<HTMLDivElement>(null);
  const previewerRef = useRef<any>(null);
  const [isLoading, setIsLoading] = useState(true);
  // 使用 useRef 保存回调函数，避免因回调函数引用变化导致重复执行
  const onErrorRef = useRef(onError);
  const onRenderedRef = useRef(onRendered);
  const hasRenderedRef = useRef(false);
  // 使用 ref 跟踪是否正在加载，防止重复执行
  const isLoadingRef = useRef(false);
  // 使用 AbortController 取消正在进行的请求
  const abortControllerRef = useRef<AbortController | null>(null);

  // 更新回调函数的引用
  useEffect(() => {
    onErrorRef.current = onError;
    onRenderedRef.current = onRendered;
  }, [onError, onRendered]);

  // 使用 useRef 保存 options，避免因引用变化导致重复执行
  const optionsRef = useRef(options);
  useEffect(() => {
    optionsRef.current = options;
  }, [options]);

  useEffect(() => {
    if (!containerRef.current) return;

    // 如果正在加载，先取消之前的请求
    if (isLoadingRef.current && abortControllerRef.current) {
      abortControllerRef.current.abort();
    }

    // 重置状态
    hasRenderedRef.current = false;
    isLoadingRef.current = true;
    
    // 创建新的 AbortController
    const abortController = new AbortController();
    abortControllerRef.current = abortController;

    const loadExcel = async () => {
      try {
        // 等待下一个 tick，确保 DOM 完全渲染
        await new Promise(resolve => setTimeout(resolve, 0));

        // 检查是否已被取消
        if (abortController.signal.aborted) {
          return;
        }

        // 确保容器元素存在
        if (!containerRef.current) {
          throw new Error('容器元素未找到');
        }

        // 准备配置选项（使用 ref 中的最新值）
        const previewOptions: any = {
          ...optionsRef.current,
        };

        // 统一使用 exceljs 加载和转换文件
        let fileData: ArrayBuffer;
        const extension = (fileExtension || '').toLowerCase();
        const isCsv = extension === 'csv';
        
        // 根据 type 处理数据
        if (type === 'url') {
          if (typeof data !== 'string') {
            throw new Error('当 type 为 "url" 时，data 必须是字符串类型');
          }

          if (abortController.signal.aborted) {
            return;
          }

          const response = await fetch(data, {
            ...requestOptions,
            signal: abortController.signal,
          });
          
          if (abortController.signal.aborted) {
            return;
          }

          if (!response.ok) {
            throw new Error(`Failed to fetch file: ${response.statusText}`);
          }
          
          const contentType = response.headers.get('content-type');
          const isCsvFileType = isCsv || isCsvFile(data, contentType);
          
          if (isCsvFileType) {
            const csvText = await response.text();
            if (abortController.signal.aborted) {
              return;
            }
            fileData = await convertCsvToExcel(csvText);
            console.log('CSV 已转换为 Excel 格式，大小:', fileData.byteLength, 'bytes');
          } else {
            fileData = await response.arrayBuffer();
          }
        } else if (type === 'arraybuffer') {
          if (!(data instanceof ArrayBuffer)) {
            throw new Error('当 type 为 "arraybuffer" 时，data 必须是 ArrayBuffer 类型');
          }
          
          // CSV 文件是文本格式，不需要 processOnlyOfficeBuffer 处理
          if (isCsv) {
            // CSV 文件直接解码为文本，然后转换为 Excel
            try {
              const text = new TextDecoder('utf-8').decode(data);
              fileData = await convertCsvToExcel(text);
              console.log('CSV 已转换为 Excel 格式，大小:', fileData.byteLength, 'bytes');
            } catch (csvError) {
              console.error('CSV 转换失败:', csvError);
              throw new Error('CSV 文件转换失败: ' + (csvError instanceof Error ? csvError.message : String(csvError)));
            }
          } else {
            // 处理 OnlyOffice 返回的数据（可能是 base64 编码的）
            fileData = processOnlyOfficeBuffer(data, fileExtension);
            
            // 检查处理后的数据是否有效
            if (!fileData || fileData.byteLength === 0) {
              throw new Error('处理后的文件数据为空');
            }
            
            console.log('处理后的文件数据大小:', fileData.byteLength, 'bytes', '类型:', extension);
          }
        } else {
          throw new Error(`不支持的类型: ${type}`);
        }
        
        // 检查是否已被取消
        if (abortController.signal.aborted) {
          return;
        }

        // 再次检查容器元素（可能在异步操作后变为 null）
        if (!containerRef.current) {
          throw new Error('容器元素在加载过程中丢失');
        }

        // 清理之前的预览器实例
        if (previewerRef.current && previewerRef.current.destroy) {
          try {
            previewerRef.current.destroy();
          } catch (e) {
            console.warn('清理之前的预览器时出错:', e);
          }
          previewerRef.current = null;
        }

        // 最终的文件数据（已经处理过 CSV 转换）
        const finalFileData = fileData;
        
        // 将 ArrayBuffer 转换为 Blob，因为 @js-preview/excel 可能需要 Blob 格式
        const fileBlob = new Blob([finalFileData], { 
          type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' 
        });

        console.log('准备预览文件，大小:', fileBlob.size, 'bytes', '类型:', extension);

        // 清理容器内容
        if (containerRef.current) {
          containerRef.current.innerHTML = '';
        }

        const previewer = jsPreviewExcel.init(containerRef.current, previewOptions);
        
        // 检查 previewer 是否成功初始化
        if (!previewer) {
          throw new Error('预览器初始化失败');
        }
        
        previewerRef.current = previewer;

        // 使用 Blob 进行预览
        console.log('开始预览 Excel 文件...');
        await previewer.preview(fileBlob);
        console.log('Excel 预览完成');
        
        // 检查是否已被取消
        if (abortController.signal.aborted) {
          return;
        }

        isLoadingRef.current = false;
        setIsLoading(false);
        
        // 使用 ref 中的回调函数，并确保只调用一次
        if (!hasRenderedRef.current) {
          hasRenderedRef.current = true;
          onRenderedRef.current?.();
        }
      } catch (error: any) {
        // 如果是取消操作，不处理错误
        if (error?.name === 'AbortError') {
          return;
        }
        
        isLoadingRef.current = false;
        setIsLoading(false);
        console.error('Excel 预览错误详情:', error);
        onErrorRef.current?.(error);
      }
    };

    loadExcel();

    return () => {
      // 取消正在进行的请求
      if (abortControllerRef.current) {
        abortControllerRef.current.abort();
        abortControllerRef.current = null;
      }
      
      // 重置状态
      isLoadingRef.current = false;
      hasRenderedRef.current = false;
      
      if (previewerRef.current && previewerRef.current.destroy) {
        try {
          previewerRef.current.destroy();
          previewerRef.current = null;
        } catch (e) {
          console.error('销毁预览器时出错:', e);
        }
      }
    };
  }, [type, data]);

  return (
    <div className="file-preview-container" style={{ width: '100%', height: '100%' }}>
      {isLoading && (
        <div style={{ textAlign: 'center', padding: '20px' }}>加载中...</div>
      )}
      <div ref={containerRef} style={{ width: '100%', height: '100%' }} />
    </div>
  );
}
