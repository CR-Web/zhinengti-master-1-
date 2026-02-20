"""
分析用户导入的模板business_blue_01.pptx，识别所有文本框
"""
import pptx
import os

def analyze_user_template(template_path):
    """分析用户导入的模板"""
    if not os.path.exists(template_path):
        print(f"❌ 模板文件不存在: {template_path}")
        return None
    
    print(f"🔍 分析用户导入的模板: {template_path}")
    
    try:
        prs = pptx.Presentation(template_path)
        
        print(f"📊 模板基本信息:")
        print(f"   总页数: {len(prs.slides)}")
        print(f"   幻灯片尺寸: {prs.slide_width}x{prs.slide_height}")
        
        # 分析每一页的文本框
        for slide_idx, slide in enumerate(prs.slides):
            print(f"\n📄 第{slide_idx+1}页分析:")
            print(f"   布局: {slide.slide_layout.name}")
            print(f"   形状总数: {len(slide.shapes)}")
            
            # 分析所有文本框
            textboxes = []
            for shape_idx, shape in enumerate(slide.shapes):
                if hasattr(shape, 'text_frame') and shape.has_text_frame:
                    text_frame = shape.text_frame
                    
                    # 获取文本框信息
                    textbox_info = {
                        'shape_index': shape_idx,
                        'slide_index': slide_idx,
                        'left': shape.left,
                        'top': shape.top,
                        'width': shape.width,
                        'height': shape.height,
                        'text': text_frame.text,
                        'font_size': None,
                        'font_name': None,
                        'font_bold': None
                    }
                    
                    # 获取字体信息
                    if text_frame and len(text_frame.paragraphs) > 0:
                        para = text_frame.paragraphs[0]
                        if len(para.runs) > 0:
                            run = para.runs[0]
                            if run.font:
                                if hasattr(run.font.size, 'pt'):
                                    textbox_info['font_size'] = run.font.size.pt
                                else:
                                    textbox_info['font_size'] = run.font.size
                                textbox_info['font_name'] = run.font.name
                                textbox_info['font_bold'] = run.font.bold
                    
                    textboxes.append(textbox_info)
            
            # 按照位置排序文本框（从上到下，从左到右）
            textboxes.sort(key=lambda x: (x['top'], x['left']))
            
            print(f"   文本框数量: {len(textboxes)}")
            
            # 输出文本框详细信息
            for i, tb in enumerate(textboxes):
                print(f"   文本框{i+1}:")
                print(f"      位置: ({tb['left']:.1f}, {tb['top']:.1f})")
                print(f"      大小: {tb['width']:.1f}x{tb['height']:.1f}")
                print(f"      字体: {tb['font_name']}, 字号: {tb['font_size']}, 粗体: {tb['font_bold']}")
                if tb['text']:
                    print(f"      文本: {tb['text'][:50]}")
                else:
                    print(f"      文本: (空白)")
        
        return {
            'total_slides': len(prs.slides),
            'slide_dimensions': (prs.slide_width, prs.slide_height),
            'textboxes_per_slide': [len([s for s in prs.slides if hasattr(s, 'text_frame') and s.has_text_frame]) for slide in prs.slides],
            'all_textboxes': textboxes
        }
    
    except Exception as e:
        print(f"❌ 分析失败: {str(e)}")
        import traceback
        print(traceback.format_exc())
        return None

if __name__ == "__main__":
    template_path = r"e:\workandstudy\trae\zhinengti-master (1)\zhinengti-master1\实例1\templates\business_blue_01.pptx"
    
    print("="*70)
    print("用户导入的模板分析工具")
    print("="*70)
    
    result = analyze_user_template(template_path)
    
    if result:
        print("\n" + "="*70)
        print("分析完成！")
        print("="*70)
        
        print(f"✅ 模板总页数: {result['total_slides']}")
        print(f"✅ 模板尺寸: {result['slide_dimensions'][0]}x{result['slide_dimensions'][1]}")
        print(f"✅ 每页文本框数量: {result['textboxes_per_slide']}")
        print(f"✅ 总文本框数量: {len(result['all_textboxes'])}")
        
        print("\n" + "="*70)
        print("建议:")
        print("1. 识别模板中的所有文本框（包括空白的）")
        print("2. 根据文本框位置和字体大小，将内容填入合适的文本框")
        print("3. 保持模板的原有样式和布局")
        print("4. 不要创建新的幻灯片，而是直接修改模板中的现有幻灯片")
        print("="*70)
    else:
        print("❌ 分析失败")