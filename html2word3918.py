from typing import Optional, List

from fastapi import FastAPI, HTTPException
from pydantic import BaseModel
import subprocess
import tempfile
import os
import uuid


from pdf2image import convert_from_path  # PDF转图片
from PIL import Image  # 图片处理
import io
import binascii
app = FastAPI(title="带字体设置的HTML转Word服务")

class HtmlToWordContent(BaseModel):
    html: str
class HtmlContent(BaseModel):
    html: str
    # 新增参数：用于图片转换的配置
    image_dpi: int = 150  # 图片清晰度，越高越清晰但文件越大
    image_format: str = "png"  # 支持 png/jpg 等格式
    # Windows用户需填写poppler路径（如"C:/poppler-23.11.0/bin"）
    poppler_path: str = None


@app.post("/convert")
def convert_html_to_word(data: HtmlToWordContent):
    with tempfile.TemporaryDirectory() as temp_dir:
        try:
            file_id = str(uuid.uuid4())
            html_path = os.path.join(temp_dir, f"{file_id}.html")
            docx_path = os.path.join(temp_dir, f"{file_id}.docx")

            # 写入HTML内容（保持不变）
            with open(html_path, "w", encoding="utf-8") as f:
                f.write(data.html)

            # 关键修改：添加 --reference-doc 参数指定模板
            # 替换为你的 template.docx 实际路径（如：/opt/template.docx 或 ./template.docx）
            #template_path = "./First Paragraph2.docx"
            template_path = "newLog3.docx"

            # 调用pandoc时应用模板（确保字体生效）
            result = subprocess.run(
                ["pandoc", html_path, "-o", docx_path, "--reference-doc", template_path],
                capture_output=True,
                text=True
            )

            if result.returncode != 0:
                raise HTTPException(status_code=500, detail=f"转换失败：{result.stderr}")

            with open(docx_path, "rb") as f:
                docx_bytes = f.read()

            return {
                "filename": f"document_{file_id}.docx",
                "file_content": docx_bytes.hex()
            }

        except Exception as e:
            print(e)
            raise HTTPException(status_code=500, detail=str(e))


# 定义请求模型（与Java端发送的数据结构对应）
class PdfRequest(BaseModel):
    pdf_hex: str  # Java端传来的PDF字节数组（Hex编码）
    dpi: int = 150  # 图片清晰度（默认150，可选100-300）
    image_format: str = "png"  # 输出格式（png/jpg，默认png）
    poppler_path: Optional[str] = None   # Windows需指定poppler的bin路径，Linux留空
    start_page: Optional[int] = None  # 起始页码（默认从第1页开始）
    end_page: Optional[int] = None  # 结束页码（默认到最后一页）

# 定义响应模型
class ImageResponse(BaseModel):
    image_hex: str  # 图片字节数组（Hex编码）
    filename: str   # 建议保存的文件名
    format: str     # 图片格式

@app.post("/convert-pdf-to-image", response_model=ImageResponse)
def convert_pdf_to_image(request: PdfRequest):
    # 验证图片格式
    if request.image_format.lower() not in ["png", "jpg", "jpeg"]:
        raise HTTPException(status_code=400, detail="仅支持png/jpg格式")

    with tempfile.TemporaryDirectory() as temp_dir:
        try:
            # 1. 将Hex编码转回PDF字节数组
            try:
                pdf_bytes = binascii.unhexlify(request.pdf_hex)
            except binascii.Error:
                raise HTTPException(status_code=400, detail="无效的PDF Hex编码")

            # 2. 写入临时PDF文件
            file_id = str(uuid.uuid4())
            pdf_path = os.path.join(temp_dir, f"{file_id}.pdf")
            with open(pdf_path, "wb") as f:
                f.write(pdf_bytes)

            # 3. PDF转图片（仅处理第一页）
            try:
                # Windows需指定poppler路径，Linux自动识别
                images = convert_from_path(
                    pdf_path,
                    dpi=request.dpi,
                    first_page=1,
                    last_page=1,
                    #poppler_path=request.poppler_path
                    # 关键：如果poppler_path为None，就不传递该参数（CentOS7自动找系统路径）
                    poppler_path=request.poppler_path if request.poppler_path is not None else None
                )
                img = images[0]  # 获取第一页图片
            except Exception as e:
                raise HTTPException(status_code=500, detail=f"PDF转图片失败：{str(e)}")

            # 4. 图片转为字节数组并Hex编码
            img_byte_io = io.BytesIO()
            img.save(img_byte_io, format=request.image_format.upper())
            image_hex = binascii.hexlify(img_byte_io.getvalue()).decode()

            # 5. 返回结果
            return {
                "image_hex": image_hex,
                "filename": f"converted_{file_id}.{request.image_format.lower()}",
                "format": request.image_format.lower()
            }

        except Exception as e:
            raise HTTPException(status_code=500, detail=f"服务错误：{str(e)}")


# 定义单张图片的响应模型
class SingleImageResponse(BaseModel):
    image_hex: str  # 图片Hex编码
    filename: str   # 带页码的文件名
    format: str     # 图片格式
    page: int       # 页码

# 定义多页图片的响应模型（列表）
class MultiImageResponse(BaseModel):
    images: List[SingleImageResponse]  # 所有页的图片信息

@app.post("/convert-pdf-to-multiImage", response_model=MultiImageResponse)
def convert_pdf_to_multiImage(request: PdfRequest):
    # 验证图片格式
    if request.image_format.lower() not in ["png", "jpg", "jpeg"]:
        raise HTTPException(status_code=400, detail="仅支持png/jpg格式")

    with tempfile.TemporaryDirectory() as temp_dir:
        try:
            # 1. Hex解码为PDF字节数组
            try:
                pdf_bytes = binascii.unhexlify(request.pdf_hex)
            except binascii.Error:
                raise HTTPException(status_code=400, detail="无效的PDF Hex编码")

            # 2. 写入临时PDF文件
            file_id = str(uuid.uuid4())
            pdf_path = os.path.join(temp_dir, f"{file_id}.pdf")
            with open(pdf_path, "wb") as f:
                f.write(pdf_bytes)

            # 3. PDF转图片（支持多页）
            try:
                # 转换指定页码范围（若未指定则转换所有页）
                images = convert_from_path(
                    pdf_path,
                    dpi=request.dpi,
                    first_page=request.start_page,  # 起始页（None则从第1页开始）
                    last_page=request.end_page,    # 结束页（None则到最后一页）
                    poppler_path=request.poppler_path
                )
                total_pages = len(images)
                if total_pages == 0:
                    raise HTTPException(status_code=400, detail="PDF无有效页面或页码范围错误")
            except Exception as e:
                raise HTTPException(status_code=500, detail=f"PDF转图片失败：{str(e)}")

            # 4. 处理每一页图片，生成响应列表
            result_images = []
            for page_num, img in enumerate(images, start=1):  # 页码从1开始
                # 图片转为字节数组并Hex编码
                img_byte_io = io.BytesIO()
                img.save(img_byte_io, format=request.image_format.upper())
                image_hex = binascii.hexlify(img_byte_io.getvalue()).decode()

                # 构造带页码的文件名
                filename = f"converted_{file_id}_page{page_num}.{request.image_format.lower()}"

                # 添加到结果列表
                result_images.append({
                    "image_hex": image_hex,
                    "filename": filename,
                    "format": request.image_format.lower(),
                    "page": page_num
                })

            # 5. 返回多页图片结果
            return {"images": result_images}

        except Exception as e:
            raise HTTPException(status_code=500, detail=f"服务错误：{str(e)}")


if __name__ == "__main__":
    import uvicorn

    uvicorn.run(app, host="0.0.0.0", port=8002, log_level="info")
