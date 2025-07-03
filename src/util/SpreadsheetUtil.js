const SpreadsheetUtil = {
    columnLetterToNumber(letter) {
        let col = 0;
        letter = letter.toUpperCase();
        for (let i = 0; i < letter.length; i++) {
            col = col * 26 + (letter.charCodeAt(i) - 'A'.charCodeAt(0) + 1);
        }
        return col;
    }
};