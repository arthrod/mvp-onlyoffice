export function processOnlyOfficeBuffer(
	fileData: ArrayBuffer,
	fileExtension?: string,
): ArrayBuffer {
	const ext = (fileExtension || "").toLowerCase()

	// CSV 和 TXT 是文本文件，直接返回原始数据
	if (["csv", "txt"].includes(ext)) {
		return fileData
	}

	// 检查 ZIP 文件头（Excel/Docx/PPT 都是 ZIP 格式）
	if (fileData.byteLength >= 4) {
		const view = new DataView(fileData, 0, 4)
		const signature = view.getUint32(0, true)

		// ZIP 文件魔数: 0x504b0304 (PK\x03\x04)
		if (signature === 0x04034b50) {
			return fileData
		} else {
			// 不是 ZIP 文件，尝试 base64 解码
			try {
				const text = new TextDecoder("utf-8").decode(fileData)
				// 验证是否是有效的 base64 字符串
				if (isValidBase64(text)) {
					return stringToBuffer(text)
				}
			} catch (e) {
				// base64 解码失败，返回原始数据
				console.warn("base64 decode failed, using original data:", e)
			}
			return fileData
		}
	}
	return fileData
}

export function isValidBase64(str: string): boolean {
	const base64Regex = /^[A-Za-z0-9+/]*={0,2}$/
	return base64Regex.test(str.trim())
}

const stringToBuffer = (string: string) => {
	const binary = atob(string)
	const bytes = new Uint8Array(binary.length)
	for (let i = 0; i < binary.length; i++) {
		bytes[i] = binary.charCodeAt(i)
	}
	return bytes.buffer
}