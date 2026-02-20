"""
分析用户提供的PPT模板，提取样式和布局信息
"""
import pptx
import os

def analyze_template(template_path):
    """分析PPT模板的结构和样式"""
    if not os.path.exists(template_path):
        print(f"❌ 模板文件不存在: {template_path}")
        return None
    
    print(f"🔍 分析模板: {template_path}")
    
    try:
        # 加载模板
        prs = pptx.Presentation(template_path)
        
        print(f"📊 模板基本信息:")
        print(f"   总页数: {len(prs.slides)}")
        print(f"   幻灯片尺寸: {prs.slide_width}x{prs.slide_height}")
        
        # 分析每一页的布局和样式
        slides_info = []
        for i, slide in enumerate(prs.slides):
            print(f"\n📄 第{i+1}页分析:")
            print(f"   布局名称: {slide.slide_layout.name}")
            print(f"   形状数量: {len(slide.shapes)}")
            
            # 分析形状
            shapes_info = []
            for j, shape in enumerate(slide.shapes):
                shape_type = type(shape).__name__
                shape_info = {
                    'index': j,
                    'type': shape_type,
                    'has_text': hasattr(shape, 'text_frame') and shape.has_text_frame,
                    'position': (shape.left, shape.top, shape.width, shape.height) if hasattr(shape, 'left') else None
                }
                
                # 如果是文本框，分析文本样式
                if shape_info['has_text']:
                    text_frame = shape.text_frame
                    if text_frame and len(text_frame.paragraphs) > 0:
                        first_para = text_frame.paragraphs[0]
                        if first_para and len(first_para.runs) > 0:
                            first_run = first_para.runs[0]
                            if first_run.font:
                                shape_info['font_name'] = first_run.font.name
                                shape_info['font_size'] = first_run.font.size.pt if hasattr(first_run.font.size, 'pt') else first_run.font.size
                                shape_info['font_bold'] = first_run.font.bold
                                shape_info['font_italic'] = first_run.font.italic
                                shape_info['font_color'] = str(first_run.font.color.rgb) if hasattr(first_run.font.color, 'rgb') else None
                
                shapes_info.append(shape_info)
            
            slide_info = {
                'slide_index': i,
                'layout_name': slide.slide_layout.name,
                'shapes': shapes_info
            }
            slides_info.append(slide_info)
        
        # 分析主题和配色
        print(f"\n🎨 主题分析:")
        if hasattr(prs, 'slide_master'):
            print(f"   幻灯片母版数量: {len(prs.slide_masters)}")
            for i, master in enumerate(prs.slide_masters):
                print(f"   母版{i+1}: {master.name}")
        
        return {
            'total_slides': len(prs.slides),
            'slide_dimensions': (prs.slide_width, prs.slide_height),
            'slides_info': slides_info,
            'theme_colors': _extract_theme_colors(prs)
        }
    except Exception as e:
        print(f"❌ 分析模板时发生错误: {str(e)}")
        import traceback
        print(f"   详细错误: {traceback.format_exc()}")
        return None

def _extract_theme_colors(prs):
    """提取主题颜色"""
    colors = {}
    
    # 尝试从幻灯片母版提取颜色
    if hasattr(prs, 'slide_masters'):
        for master in prs.slide_masters:
            if hasattr(master, 'theme'):
                theme = master.theme
                if hasattr(theme, 'color_scheme'):
                    color_scheme = theme.color_scheme
                    if hasattr(color_scheme, 'colors'):
                        scheme_colors = color_scheme.colors
                        if len(scheme_colors) > 0:
                            colors['accent1'] = str(scheme_colors[0].rgb) if hasattr(scheme_colors[0], 'rgb') else None
                            colors['accent2'] = str(scheme_colors[1].rgb) if hasattr(scheme_colors[1], 'rgb') else None
                            colors['background'] = str(scheme_colors[2].rgb) if hasattr(scheme_colors[2], 'rgb') else None
                            colors['text'] = str(scheme_colors[3].rgb) if hasattr(scheme_colors[3], 'rgb') else None
    
    return colors

if __name__ == "__main__":
    template_path = r"e:\workandstudy\trae\zhinengti-master (1)\zhinengti-master1\实例1\样例PPT\3.pptx"
    
    print("="*70)
    print("PPT模板分析工具")
    print("="*70)
    
    result = analyze_template(template_path)
    
    if result:
        print("\n" + "="*70)
        print("分析完成！")
        print("="*70)
        
        # 输出关键信息
        print(f"✅ 模板总页数: {result['total_slides']}")
        print(f"✅ 模板尺寸: {result['slide_dimensions'][0]}x{result['slide_dimensions'][1]}")
        
        # 输出每页的布局信息
        print("\n📋 各页布局信息:")
        for slide in result['slides_info']:
            print(f"  第{slide['slide_index']+1}页: {slide['layout_name']}")
            print(f"    形状数量: {len(slide['shapes'])}")
            
            # 显示有文本样式的形状
            text_shapes = [s for s in slide['shapes'] if s['has_text']]
            if text_shapes:
                print(f"    文本形状: {len(text_shapes)}")
                for shape in text_shapes:
                    if 'font_name' in shape:
                        print(f"      字体: {shape['font_name']}, 大小: {shape['font_size']}, 粗体: {shape['font_bold']}")
                    if 'font_color' in shape and shape['font_color']:
                        print(f"      颜色: {shape['font_color']}")
    else:
        print("❌ 模板分析失败")
