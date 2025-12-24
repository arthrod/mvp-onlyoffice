'use client';

import { useState, Suspense, lazy, useMemo, useCallback, useEffect } from 'react';

const ExcelPreview = lazy(() => import('./excel'));
const DocxPreview = lazy(() => import('./docx'));
const PptPreview = lazy(() => import('./ppt'));

export default function TestPage() {
  const [activeTab, setActiveTab] = useState<'excel' | 'docx' | 'ppt'>('excel');
  const [excelData, setExcelData] = useState<ArrayBuffer | null>(null);
  const [docxData, setDocxData] = useState<ArrayBuffer | null>(null);
  const [pptData, setPptData] = useState<ArrayBuffer | null>(null);
  const [loading, setLoading] = useState(true);

  // 加载文件的 ArrayBuffer
  useEffect(() => {
    const loadFiles = async () => {
      try {
        // 加载 Excel 文件 (CSV)
        const excelResponse = await fetch('/test.csv');
        const excelArrayBuffer = await excelResponse.arrayBuffer();
        setExcelData(excelArrayBuffer);

        // 加载 DOCX 文件
        const docxResponse = await fetch('/test.docx');
        const docxArrayBuffer = await docxResponse.arrayBuffer();
        setDocxData(docxArrayBuffer);

        // 加载 PPT 文件
        const pptResponse = await fetch('/test.pptx');
        const pptArrayBuffer = await pptResponse.arrayBuffer();
        setPptData(pptArrayBuffer);

        setLoading(false);
      } catch (error) {
        console.error('加载文件失败:', error);
        setLoading(false);
      }
    };

    loadFiles();
  }, []);

  // 使用 useMemo 稳定 options 对象引用
  const excelOptions = useMemo(() => ({
    minColLength: 0,
    minRowLength: 0,
  }), []);

  // 使用 useCallback 稳定回调函数引用
  const handleExcelError = useCallback((error: any) => {
    console.error('Excel 预览错误:', error);
  }, []);

  const handleExcelRendered = useCallback(() => {
    console.log('Excel 渲染完成');
  }, []);

  return (
    <div style={{ width: '100%', height: '100vh', display: 'flex', flexDirection: 'column' }}>
      {/* 标签页导航 */}
      <div style={{ 
        display: 'flex', 
        gap: '8px', 
        padding: '16px', 
        borderBottom: '1px solid #e0e0e0',
        backgroundColor: '#f5f5f5'
      }}>
        <button
          onClick={() => setActiveTab('excel')}
          style={{
            padding: '8px 16px',
            border: 'none',
            borderRadius: '4px',
            cursor: 'pointer',
            backgroundColor: activeTab === 'excel' ? '#1890ff' : '#fff',
            color: activeTab === 'excel' ? '#fff' : '#333',
            fontWeight: activeTab === 'excel' ? 'bold' : 'normal',
          }}
        >
          Excel 预览
        </button>
        <button
          onClick={() => setActiveTab('docx')}
          style={{
            padding: '8px 16px',
            border: 'none',
            borderRadius: '4px',
            cursor: 'pointer',
            backgroundColor: activeTab === 'docx' ? '#1890ff' : '#fff',
            color: activeTab === 'docx' ? '#fff' : '#333',
            fontWeight: activeTab === 'docx' ? 'bold' : 'normal',
          }}
        >
          DOCX 预览
        </button>
        <button
          onClick={() => setActiveTab('ppt')}
          style={{
            padding: '8px 16px',
            border: 'none',
            borderRadius: '4px',
            cursor: 'pointer',
            backgroundColor: activeTab === 'ppt' ? '#1890ff' : '#fff',
            color: activeTab === 'ppt' ? '#fff' : '#333',
            fontWeight: activeTab === 'ppt' ? 'bold' : 'normal',
          }}
        >
          PPT 预览
        </button>
      </div>

      {/* 预览内容区域 */}
      <div style={{ flex: 1, overflow: 'hidden' }}>
        {loading ? (
          <div style={{ 
            display: 'flex', 
            justifyContent: 'center', 
            alignItems: 'center', 
            height: '100%',
            fontSize: '16px',
            color: '#666'
          }}>
            加载文件中...
          </div>
        ) : (
          <Suspense fallback={
            <div style={{ 
              display: 'flex', 
              justifyContent: 'center', 
              alignItems: 'center', 
              height: '100%',
              fontSize: '16px',
              color: '#666'
            }}>
              加载中...
            </div>
          }>
            {activeTab === 'excel' && excelData && (
              <ExcelPreview
                type="arraybuffer"
                data={excelData}
                options={excelOptions}
                onError={handleExcelError}
                onRendered={handleExcelRendered}
              />
            )}
            {activeTab === 'docx' && docxData && (
              <DocxPreview
                type="arraybuffer"
                data={docxData}
                options={{}}
                onError={(error) => {
                  console.error('DOCX 预览错误:', error);
                }}
                onRendered={() => {
                  console.log('DOCX 渲染完成');
                }}
              />
            )}
            {activeTab === 'ppt' && pptData && (
              <PptPreview
                type="arraybuffer"
                data={pptData}
                onError={(error) => {
                  console.error('PPT 预览错误:', error);
                }}
                onRendered={() => {
                  console.log('PPT 渲染完成');
                }}
              />
            )}
          </Suspense>
        )}
      </div>
    </div>
  );
}
