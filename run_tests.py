from tests import test_word_basic, test_excel_basic, test_ppt_basic, test_wps_probe, test_word_read_text, test_excel_read_used, test_ppt_read_text

def main():
    test_word_basic.test_word_flow()
    test_excel_basic.test_excel_flow()
    test_ppt_basic.test_ppt_flow()
    test_wps_probe.test_ket_probe()
    test_word_read_text.test_word_get_text_document()
    test_excel_read_used.test_excel_used_range()
    test_ppt_read_text.test_ppt_get_text()
    print("OK")

if __name__ == "__main__":
    main()

