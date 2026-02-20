"""
分析PPT模板中的文本框，识别标题框、内容框等
"""
import pptx
import os

def analyze_template_textboxes(template_path):
    """分析模板中的文本框"""
    if not os.path.exists(template_path):
        print(f"❌ 模板文件不存在: {template_path}")
        return None
    
    print(f"🔍 分析模板: {template_path}")
    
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
                    if text_frame and len(text_frame.paragraphs) > 0:
                        # 这是一个有文本的文本框
                        textbox_info = {
                            'shape_index': shape_idx,
                            'shape_type': type(shape).__name__,
                            'left': shape.left,
                            'top': shape.top,
                            'width': shape.width,
                            'height': shape.height,
                            'text': text_frame.text[:50],  # 只显示前50个字符
                            'font_size': text_frame.paragraphs[0].runs[0].font.size.pt if len(text_frame.paragraphs) > 0 and len(text_frame.paragraphs[0].runs) > 0 else None,
                            'font_name': text_frame.paragraphs[0].runs[0].font.name if len(text_frame.paragraphs) > 0 and len(text_frame.paragraphs[0].runs) > 0 else None
                        }
                        textboxes.append(textbox_info)
            
            # 按照位置排序文本框（从上到下，从左到右）
            textboxes.sort(key=lambda x: (x['top'], x['left']))
            
            print(f"   文本框数量: {len(textboxes)}")
            
            # 输出文本框信息
            for i, tb in enumerate(textboxes):
                print(f"   文本框{i+1}: 位置({tb['left']:.1f}, {tb['top']:.1f}), 大小({tb['width']:.1f}x{tb['height']:.1f}), 字体: {tb['font_name']}, 字号: {tb['font_size']}")
                if tb['text']:
                    print(f"      文本: {tb['text']}")
        
        return {
            'total_slides': len(prs.slides),
            'slide_dimensions': (prs.slide_width, prs.slide_height),
            'textboxes_per_slide': [len([s for s in prs.slides if hasattr(s, 'text_frame') and s.has_text_frame and len(s.text_frame.paragraphs) > 0]) for slide in prs.slides],
            'all_textboxes': textboxes
        }
    
    except Exception as e:
        print(f"❌ 分析失败: {str(e)}")
        return None

def classify_textboxes(textboxes):
    """分类文本框：标题框、内容框等"""
    if not textboxes:
        return []
    
    # 根据位置和大小分类
    classified = {
        'title': [],
        'subtitle': [],
        'content': [],
        'other': []
    }
    
    for tb in textboxes:
        # 根据位置和大小判断
        if tb['top'] < 1.0:  # 靠近顶部
            if tb['font_size'] > 20:  # 大字体
                classified['title'].append(tb)
            else:
                classified['subtitle'].append(tb)
        elif tb['top'] < 3.0 and tb['font_size'] <= 20:  # 中等位置，中等字体
            classified['content'].append(tb)
        else:  # 底部或小字体
            classified['other'].append(tb)
    
    return classified

if __name__ == "__main__":
    template_path = r"e:\workandstudy\trae\zhinengti-master (1)\zhinengti-master1\实例1\templates\business_blue_01.pptx"
    
    print("="*70)
    print("PPT模板文本框分析工具")
    print("="*70)
    
    result = analyze_template_textboxes(template_path)
    
    if result:
        print("\n" + "="*70)
        print("分析完成！")
        print("="*70)
        
        print(f"✅ 模板总页数: {result['total_slides']}")
        print(f"✅ 模板尺寸: {result['slide_dimensions'][0]}x{result['slide_dimensions'][1]}")
        print(f"✅ 每页文本框数量: {result['textboxes_per_slide']}")
        print(f"✅ 总文本框数量: {len(result['all_textboxes'])}")
        
        # 分类文本框
        print("\n🎨 文本框分类:")
        classified = classify_textboxes(result['all_textboxes'])
        print(f"   标题框: {len(classified['title'])}个")
        print(f"   副标题框: {len(classified['subtitle'])}个")
        print(f"   内容框: {len(classified['content'])}个")
        print(f"   其他框: {len(classified['other'])}个")
        
        # 显示每个类别的详细信息
        if classified['title']:
            print("\n📋 标题框详情:")
            for tb in classified['title']:
                print(f"   位置({tb['left']:.1f}, {tb['top']:.1f}), 大小({tb['width']:.1f}x{tb['height']:.1f})")
        
        if classified['subtitle']:
            print("\n📋 副标题框详情:")
            for tb in classified['subtitle']:
                print(f"   位置({tb['left']:.1f}, {tb['top']:.1f}), 大小({tb['width']:.1f}x{tb['height']:.1f})")
        
        if classified['content']:
            print("\n📋 内容框详情:")
            for tb in classified['content']:
                print(f"   位置({tb['left']:.1f}, {tb['top']:.1f}), 大小({tb['width']:.1f}x{tb['height']:.1f})")
        
        print("\n" + "="*70)
        print("建议:")
        print("1. 根据文本框位置和大小，将内容填入对应的文本框")
        print("2. 标题内容填入顶部的大字体文本框")
        print("3. 副标题内容填入顶部中等字体文本框")
        print("4. 主要内容填入中部中等字体文本框")
        print("5. 其他内容填入底部小字体文本框")
        print("="*70)
    else:
        print("❌ 分析失败")