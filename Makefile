BUILD_DIR := build
PPT := $(BUILD_DIR)/第28组-AIGC工程伦理思考.pptx
PDF := $(BUILD_DIR)/丁锐-71295902014-AIGC工程伦理风险及其治理路径研究.pdf
SCRIPT := $(BUILD_DIR)/ppt讲解稿.md

.PHONY: all ppt pdf collect clean

all: collect

ppt:
	$(MAKE) -C ppt

pdf:
	$(MAKE) -C pdf

collect: ppt pdf | $(BUILD_DIR)
	cp ppt/build/AIGC工程伦理思考.pptx $(PPT)
	cp pdf/build/main.pdf $(PDF)
	cp ppt/讲解稿.md $(SCRIPT)

$(BUILD_DIR):
	mkdir -p $(BUILD_DIR)

clean:
	$(MAKE) -C ppt clean
	$(MAKE) -C pdf clean
	rm -rf $(BUILD_DIR)
