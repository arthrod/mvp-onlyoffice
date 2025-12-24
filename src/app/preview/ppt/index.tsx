'use client';
import { useEffect, useRef, useState } from "react"
import { init } from "pptx-preview"
import { processOnlyOfficeBuffer } from "../utils"

export interface PptPreviewProps {
	type: "url" | "arraybuffer"
	data: string | ArrayBuffer
	options?: Record<string, any>
	onError?: (error: any) => void
	onRendered?: () => void
}

export default function PptPreview({
	type,
	data,
	options = {},
	onError,
	onRendered,
}: PptPreviewProps) {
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
		const container = containerRef.current
		if (!container) return

		// 取消之前的请求
		if (abortControllerRef.current) {
			abortControllerRef.current.abort()
		}

		const abortController = new AbortController()
		abortControllerRef.current = abortController

		const loadPptx = async () => {
			try {
				let arrayBuffer: ArrayBuffer

				// 根据 type 处理数据
				if (type === "url") {
					if (typeof data !== "string") {
						throw new Error('当 type 为 "url" 时，data 必须是字符串类型')
					}

					// 如果是字符串 URL，通过 fetch 获取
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
					arrayBuffer = processOnlyOfficeBuffer(data, "pptx")
				} else {
					throw new Error(`不支持的类型: ${type}`)
				}

				if (abortController.signal.aborted) {
					return
				}

				// 清理之前的预览器实例
				if (previewerRef.current && previewerRef.current.destroy) {
					try {
						previewerRef.current.destroy()
					} catch (e) {
						console.warn("清理之前的预览器时出错:", e)
					}
					previewerRef.current = null
				}

				// 清空容器内容，防止重复渲染 wrapper
				if (container) {
					container.innerHTML = ""
				}

				// 自动计算容器的可用尺寸
				const calculateAutoDimensions = () => {
					// 获取容器的父元素尺寸
					const parentElement = container.parentElement
					if (parentElement) {
						const parentRect = parentElement.getBoundingClientRect()
						const computedStyle = window.getComputedStyle(parentElement)
						
						// 计算可用宽度（减去 padding）
						const paddingLeft = parseFloat(computedStyle.paddingLeft) || 0
						const paddingRight = parseFloat(computedStyle.paddingRight) || 0
						const paddingTop = parseFloat(computedStyle.paddingTop) || 0
						const paddingBottom = parseFloat(computedStyle.paddingBottom) || 0
						
						const availableWidth = parentRect.width - paddingLeft - paddingRight
						const availableHeight = parentRect.height - paddingTop - paddingBottom
						
						// 如果父元素尺寸有效，返回计算后的尺寸
						if (parentRect.width > 0 && parentRect.height > 0) {
							return {
								width: availableWidth > 0 ? Math.floor(availableWidth) : undefined,
								height: availableHeight > 0 ? Math.floor(availableHeight) : undefined,
							}
						}
					}
					// 如果无法获取父元素尺寸，尝试使用窗口尺寸
					if (typeof window !== 'undefined') {
						return {
							width: window.innerWidth,
							height: window.innerHeight,
						}
					}
					return {}
				}

				// 等待下一个渲染帧，确保 DOM 完全准备好
				await new Promise(resolve => requestAnimationFrame(resolve))

				// 合并自动计算的尺寸到 options（如果 options 中没有指定宽高）
				const autoDimensions = calculateAutoDimensions()
				const finalOptions = {
					...optionsRef.current,
					// 只有在 options 中没有指定时才使用自动计算的尺寸
					width: optionsRef.current.width ?? autoDimensions.width,
					height: optionsRef.current.height ?? autoDimensions.height,
				}

				// 初始化 pptx-preview
				const pptxViewer = init(container, finalOptions)
				previewerRef.current = pptxViewer

				// 预览文件
				pptxViewer.preview(arrayBuffer)

				if (abortController.signal.aborted) {
					return
				}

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

		loadPptx()

		return () => {
			// 取消正在进行的请求
			if (abortControllerRef.current) {
				abortControllerRef.current.abort()
				abortControllerRef.current = null
			}

			// 清理预览器实例
			if (previewerRef.current && previewerRef.current.destroy) {
				try {
					previewerRef.current.destroy()
				} catch (e) {
					console.error("销毁预览器时出错:", e)
				}
				previewerRef.current = null
			}

			// 清空容器内容，防止残留的 wrapper
			if (container) {
				container.innerHTML = ""
			}
		}
	}, [type, data])

	return (
		<div
			className="file-preview-container"
			style={{ width: "100%", height: "100%"}}
		>
			{isLoading && <div style={{ textAlign: "center", padding: "20px" }}>加载中...</div>}
			<div
				ref={containerRef}
				style={{
					width: "100%",
					height: "100%",
				}}
			/>
		</div>
	)
}

