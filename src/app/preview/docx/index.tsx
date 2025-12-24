'use client';

import { useEffect, useRef, useState } from "react"
import { renderAsync } from "docx-preview"
import { processOnlyOfficeBuffer } from "../utils"

export interface DocxPreviewProps {
	type: "url" | "arraybuffer"
	data: string | ArrayBuffer
	options?: Record<string, any>
	onError?: (error: any) => void
	onRendered?: () => void
}

export default function DocxPreview({
	type,
	data,
	options = {},
	onError,
	onRendered,
}: DocxPreviewProps) {
	const containerRef = useRef<HTMLDivElement>(null)
	const previewerRef = useRef<any>(null)
	const [isLoading, setIsLoading] = useState(true)
	const onErrorRef = useRef(onError)
	const onRenderedRef = useRef(onRendered)
	const optionsRef = useRef(options)
	const abortControllerRef = useRef<AbortController | null>(null)

	// 更新回调函数和选项的引用
	useEffect(() => {
		onErrorRef.current = onError
		onRenderedRef.current = onRendered
		optionsRef.current = options
	}, [onError, onRendered, options])

	useEffect(() => {
		if (!containerRef.current) return

		// 取消之前的请求
		if (abortControllerRef.current) {
			abortControllerRef.current.abort()
		}

		const abortController = new AbortController()
		abortControllerRef.current = abortController

		const loadDocx = async () => {
			try {
				let arrayBuffer: ArrayBuffer

				// 根据 type 处理数据
				if (type === "url") {
					if (typeof data !== "string") {
						throw new Error('当 type 为 "url" 时，data 必须是字符串类型')
					}

					// 如果是 URL，通过 fetch 获取文件
					const response = await fetch(data, {
						signal: abortController.signal,
					})

					if (abortController.signal.aborted) {
						return
					}

					if (!response.ok) {
						throw new Error(`Failed to fetch file: ${response.statusText}`)
					}

					arrayBuffer = await response.arrayBuffer()
				} else if (type === "arraybuffer") {
					if (!(data instanceof ArrayBuffer)) {
						throw new Error('当 type 为 "arraybuffer" 时，data 必须是 ArrayBuffer 类型')
					}
					// 处理 buffer（可能是 base64 编码的，需要解码）
					arrayBuffer = processOnlyOfficeBuffer(data, "docx")
				} else {
					throw new Error(`不支持的类型: ${type}`)
				}

				if (abortController.signal.aborted) {
					return
				}

				// 确保容器元素存在
				if (!containerRef.current) {
					throw new Error("容器元素未找到")
				}

				// 清理之前的预览内容
				if (previewerRef.current) {
					containerRef.current.innerHTML = ""
					previewerRef.current = null
				}

				// 使用 docx-preview 渲染文档
				await renderAsync(arrayBuffer, containerRef.current, undefined, {
					...optionsRef.current,
				})

				if (abortController.signal.aborted) {
					return
				}

				// 标记已渲染
				previewerRef.current = true

				setIsLoading(false)
				onRenderedRef.current?.()
			} catch (error: any) {
				// 如果是取消操作，不处理错误
				if (error?.name === "AbortError") {
					return
				}

				setIsLoading(false)
				onErrorRef.current?.(error)
			}
		}

		loadDocx()

		return () => {
			// 取消正在进行的请求
			if (abortControllerRef.current) {
				abortControllerRef.current.abort()
				abortControllerRef.current = null
			}

			// 清理预览内容
			if (containerRef.current && previewerRef.current) {
				try {
					containerRef.current.innerHTML = ""
				} catch (e) {
					console.error("清理预览内容时出错:", e)
				}
				previewerRef.current = null
			}
		}
	}, [type, data])

	return (
		<div
			className="file-preview-container"
			style={{ width: "100%", height: "100%", overflow: "scroll" }}
		>
			{isLoading && <div style={{ textAlign: "center", padding: "20px" }}>加载中...</div>}
			<div ref={containerRef} style={{ width: "100%", height: "100%" }} />
		</div>
	)
}
