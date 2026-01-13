import language_tool_python

print('python', __import__('sys').version)

# Test English
try:
    t_en = language_tool_python.LanguageTool('en-US')
    res_en = t_en.check('This are a testt.')
    print('en-US OK, issues:', len(res_en))
    if res_en:
        print('en example message:', res_en[0].message)
except Exception as e:
    print('en-US ERR', e)

# Test Korean
try:
    t_ko = language_tool_python.LanguageTool('ko')
    res_ko = t_ko.check('이것은 테스트 입니다.')
    print('ko OK, issues:', len(res_ko))
    if res_ko:
        print('ko example message:', res_ko[0].message)
except Exception as e:
    print('ko ERR', e)

# hanspell test
try:
    from hanspell import spell_checker
    txt = '이것은테스트입니다.'
    r = spell_checker.check(txt)
    print('hanspell OK, corrected:', getattr(r,'checked',None))
except Exception as e:
    print('hanspell ERR', e)
