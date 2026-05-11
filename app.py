"""
PDF to Word Converter Web Application
支持多PDF合并、文字提取、图片保留、图片增强处理
"""

import os
import io
import uuid
import fitz  # PyMuPDF
from datetime import datetime
from flask import Flask, render_template, request, send_file, jsonify
from werkzeug.utils import secure_filename
from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from PIL import Image, ImageEnhance

app = Flask(__name__)

# 配置
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_FOLDER = os.path.join(BASE_DIR, 'uploads')
OUTPUT_FOLDER = os.path.join(BASE_DIR, 'outputs')

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['OUTPUT_FOLDER'] = OUTPUT_FOLDER
app.config['MAX_CONTENT_LENGTH'] = 100 * 1024 * 1024

ALLOWED_EXTENSIONS = {'pdf'}


def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


def get_unique_filename(filename):
    ext = filename.rsplit('.', 1)[1].lower()
    unique_name = f"{uuid.uuid4().hex}_{datetime.now().strftime('%Y%m%d%H%M%S')}.{ext}"
    return unique_name


def enhance_image_for_print(image):
    """增强图片打印效果"""
    try:
        enhancer = ImageEnhance.Contrast(image)
        image = enhancer.enhance(1.5)
        
        enhancer = ImageEnhance.Brightness(image)
        image = enhancer.enhance(0.715)
        
        enhancer = ImageEnhance.Sharpness(image)
        image = enhancer.enhance(1.3)
        
        return image
    except Exception as e:
        print(f"图片增强失败: {e}")
        return image


def extract_images_from_page(page, page_num, enhance=True):
    """从PDF页面提取图片"""
    images = []
    try:
        image_list = page.get_images(full=True)
        
        for img in image_list:
            xref = img[0]
            base_image = page.parent.extract_image(xref)
            image_bytes = base_image["image"]
            
            image = Image.open(io.BytesIO(image_bytes))
            
            if image.mode in ('RGBA', 'P'):
                image = image.convert('RGB')
            elif image.mode != 'RGB':
                image = image.convert('RGB')
            
            if enhance:
                image = enhance_image_for_print(image)
            
            img_io = io.BytesIO()
            image.save(img_io, format='PNG')
            img_io.seek(0)
            
            images.append({
                'data': img_io,
                'width': image.width,
                'height': image.height
            })
    except Exception as e:
        print(f"提取第{page_num}页图片出错: {e}")
    
    return images


def set_paragraph_spacing(paragraph, before=0, after=0, line_spacing=1.0):
    """设置段落间距"""
    paragraph.paragraph_format.space_before = Pt(before)
    paragraph.paragraph_format.space_after = Pt(after)
    paragraph.paragraph_format.line_spacing = line_spacing


def merge_pdfs_to_docx(pdf_paths, output_path, mode='with_images', image_layout='inline', enhance_images=True):
    """合并多个PDF到一个Word文档"""
    doc = Document()
    
    # 设置文档默认样式，减少默认间距
    style = doc.styles['Normal']
    style.paragraph_format.space_before = Pt(0)
    style.paragraph_format.space_after = Pt(6)
    style.paragraph_format.line_spacing = 1.15
    
    first_content = True
    total_pages = 0
    content_pages = 0
    
    for pdf_index, pdf_path in enumerate(pdf_paths):
        pdf_document = fitz.open(pdf_path)
        
        for page_num in range(len(pdf_document)):
            page = pdf_document[page_num]
            total_pages += 1
            
            # 提取文字
            text = page.get_text()
            has_text = bool(text and text.strip())
            
            # 提取图片
            images = []
            if mode == 'with_images':
                images = extract_images_from_page(page, page_num + 1, enhance_images)
            
            # 判断是否有内容
            has_content = has_text or len(images) > 0
            
            if not has_content:
                print(f"跳过空白页: PDF{pdf_index+1} 第{page_num + 1}页")
                continue
            
            # 有内容：如果不是第一个内容页，添加分页符
            if not first_content:
                doc.add_page_break()
            
            first_content = False
            content_pages += 1
            
            # ========== 添加内容 ==========
            
            # 大图模式：每页只保留第一张图片，图片占页面85%
            if mode == 'with_images' and image_layout == 'overlay' and images:
                # 只取第一张图片
                img_data = images[0]
                try:
                    # A4页面：宽8.27英寸，高11.69英寸
                    # 考虑页边距后可用区域约：宽7.5英寸，高10英寸
                    # 图片占85%：宽约6.4英寸，高约8.5英寸
                    max_width_inches = 6.5   # 最大宽度
                    max_height_inches = 8.5  # 最大高度
                    
                    img_ratio = img_data['width'] / img_data['height']
                    
                    # 计算合适的尺寸
                    if img_ratio > max_width_inches / max_height_inches:
                        # 图片较宽，按宽度限制
                        img_width = Inches(max_width_inches)
                    else:
                        # 图片较高，按高度限制
                        img_width = Inches(max_height_inches * img_ratio)
                    
                    # 添加图片段落
                    img_para = doc.add_paragraph()
                    img_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    set_paragraph_spacing(img_para, before=0, after=0)
                    
                    run = img_para.add_run()
                    run.add_picture(img_data['data'], width=img_width)
                    
                except Exception as e:
                    print(f"添加图片出错: {e}")
            
            # 添加文字
            if has_text:
                text_lines = [line.strip() for line in text.split('\n') if line.strip()]
                for line in text_lines:
                    p = doc.add_paragraph(line)
                    set_paragraph_spacing(p, before=0, after=6, line_spacing=1.15)
            
            # 行内模式：文字后添加图片（每页只保留第一张）
            if mode == 'with_images' and image_layout == 'inline' and images:
                # 只取第一张图片
                img_data = images[0]
                try:
                    # 行内模式：图片宽度占页面80%
                    max_width = Inches(6.0)
                    img_width = Inches(img_data['width'] / 96)
                    
                    if img_width > max_width:
                        img_width = max_width
                    
                    img_para = doc.add_paragraph()
                    img_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    set_paragraph_spacing(img_para, before=6, after=6)
                    
                    run = img_para.add_run()
                    run.add_picture(img_data['data'], width=img_width)
                    
                except Exception as e:
                    print(f"添加图片出错: {e}")
        
        pdf_document.close()
    
    doc.save(output_path)
    print(f"转换完成: 总页数 {total_pages}, 有效内容页 {content_pages}")


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/upload', methods=['POST'])
def upload_file():
    """处理文件上传和转换"""
    files = request.files.getlist('files')
    
    if not files or all(f.filename == '' for f in files):
        return jsonify({'success': False, 'error': '没有选择文件'})
    
    valid_files = [f for f in files if f and allowed_file(f.filename)]
    
    if not valid_files:
        return jsonify({'success': False, 'error': '请选择PDF文件'})
    
    mode = request.form.get('mode', 'with_images')
    image_layout = request.form.get('image_layout', 'inline')
    enhance_images = request.form.get('enhance_images', 'true') == 'true'
    
    try:
        pdf_paths = []
        original_names = []
        
        for file in valid_files:
            original_filename = secure_filename(file.filename)
            pdf_filename = get_unique_filename(original_filename)
            pdf_path = os.path.join(app.config['UPLOAD_FOLDER'], pdf_filename)
            file.save(pdf_path)
            pdf_paths.append(pdf_path)
            original_names.append(original_filename.rsplit('.', 1)[0])
        
        timestamp = datetime.now().strftime('%Y%m%d%H%M%S')
        docx_filename = f"merged_{timestamp}.docx"
        docx_path = os.path.join(app.config['OUTPUT_FOLDER'], docx_filename)
        
        merge_pdfs_to_docx(pdf_paths, docx_path, mode, image_layout, enhance_images)
        
        for pdf_path in pdf_paths:
            if os.path.exists(pdf_path):
                os.remove(pdf_path)
        
        return jsonify({
            'success': True,
            'download_url': f'/download/{docx_filename}',
            'filename': f"{'_'.join(original_names[:3])}{'...' if len(original_names) > 3 else ''}.docx",
            'merged_count': len(pdf_paths),
            'mode': mode,
            'image_layout': image_layout,
            'enhanced': enhance_images
        })
        
    except Exception as e:
        for pdf_path in pdf_paths:
            if os.path.exists(pdf_path):
                os.remove(pdf_path)
        return jsonify({'success': False, 'error': f'转换失败: {str(e)}'})


@app.route('/download/<filename>')
def download_file(filename):
    """下载转换后的文件"""
    try:
        file_path = os.path.join(app.config['OUTPUT_FOLDER'], filename)
        if not os.path.exists(file_path):
            return jsonify({'success': False, 'error': '文件不存在或已过期'})
        
        return send_file(
            file_path,
            as_attachment=True,
            download_name=filename
        )
    except Exception as e:
        return jsonify({'success': False, 'error': f'下载失败: {str(e)}'})


@app.route('/cleanup', methods=['POST'])
def cleanup_file():
    """清理已下载的文件"""
    filename = request.json.get('filename')
    if filename:
        file_path = os.path.join(app.config['OUTPUT_FOLDER'], filename)
        if os.path.exists(file_path):
            try:
                os.remove(file_path)
            except:
                pass
    return jsonify({'success': True})


if __name__ == '__main__':
    print("=" * 50)
    print("PDF to Word Converter - Python Backend")
    print("支持多PDF合并、图片增强")
    print("访问地址: http://127.0.0.1:5000")
    print("=" * 50)
    app.run(debug=True, host='127.0.0.1', port=5000)
