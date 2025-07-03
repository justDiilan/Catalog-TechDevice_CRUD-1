const SpreadsheetUtil = {
    /**
     * A->1, Z->26, AA->27…
     */
    columnLetterToNumber(letters) {
        const A = 'A'.charCodeAt(0);
        return letters.toUpperCase().split('')
            .reduce((r, c) => r * 26 + (c.charCodeAt(0) - A + 1), 0);
    }
};