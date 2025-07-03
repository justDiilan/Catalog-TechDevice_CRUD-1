const InputParser = {
    parseRowRangeInput(input, baseRow, maxRowOffset) {
        input = input.replace(/і/g, ",").replace(/ /g, "");
        const parts = input.split(",");
        const indices = new Set();
        for (let part of parts) {
            if (/^\d+$/.test(part)) {
                const num = parseInt(part, 10);
                if (num >= 1 && num <= maxRowOffset) indices.add(baseRow + num - 1);
            } else if (/^(\d+)[\:-](\d+)$/.test(part)) {
                const [, start, end] = part.match(/(\d+)[\:-](\d+)/);
                let s = parseInt(start, 10), e = parseInt(end, 10);
                if (s > e) [s, e] = [e, s];
                for (let i = s; i <= e; i++) {
                    if (i >= 1 && i <= maxRowOffset) indices.add(baseRow + i - 1);
                }
            }
        }
        return Array.from(indices).sort((a, b) => a - b);
    }
};