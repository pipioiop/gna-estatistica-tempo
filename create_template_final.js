const XLSX = require('xlsx');

function createLIVRESTemplate(filename) {
    const ws_data = [
        ["Data", "2024-02-08"],              // Row 1
        ["Hora", "21:00"],                   // Row 2
        ["Local", "Pavilhão GNA"],           // Row 3
        ["Competicao", "Campeonato Nacional"], // Row 4
        ["Jornada", "12"],                  // Row 5
        ["Equipa Casa", "GNA FAFE"],         // Row 6
        ["Equipa Adversaria", "ADVERSARIO"],  // Row 7
        ["Sigla Casa", "GNA"],               // Row 8
        ["Sigla Adversaria", "ADV"],         // Row 9
        ["Equipa Analisada", "GNA FAFE"],    // Row 10
        [],                                  // Row 11
        [],                                  // Row 12
        ["ID", "Número", "Primeiro Nome", "Último Nome", "Posição", "Unidade LIVRES (X)"], // Row 13 (Header)
        // Jogadores começam na linha 14
        [1, 1, "Guarda", "Redes", "GR", ""],       // Row 14
        [2, 2, "Fixo", "Um", "FIXO", "X"],
        [3, 3, "Ala", "Esquerda", "ALA", "X"],
        [4, 4, "Ala", "Direita", "ALA", "X"],
        [5, 5, "Pivot", "Um", "PIVOT", "X"],
        [6, 6, "Jogador", "Suplente", "ALA", ""],
        [7, 7, "Jogador", "Sete", "ALA", ""],
        [8, 8, "Jogador", "Oito", "ALA", ""],
        [9, 9, "Jogador", "Nove", "ALA", ""],
        [10, 10, "Jogador", "Dez", "ALA", ""],
        [11, 11, "Jogador", "Onze", "ALA", ""],
        [12, 12, "Guarda", "Suplente", "GR", ""],
        [13, 13, "Jogador", "Treze", "FIXO", ""],
        [14, 14, "Jogador", "Catorze", "PIVOT", ""],
        [15, 15, "Jogador", "Quinze", "ALA", ""],
        [16, 16, "Jogador", "Dezasseis", "ALA", ""]
    ];

    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(ws_data);

    // Ajustar largura das colunas
    const wscols = [
        { wch: 10 }, // A: ID
        { wch: 10 }, // B: Número
        { wch: 20 }, // C: Nome
        { wch: 25 }, // D: Apelido
        { wch: 15 }, // E: Posição
        { wch: 25 }  // F: LIVRES
    ];
    ws['!cols'] = wscols;

    XLSX.utils.book_append_sheet(wb, ws, "Equipa");
    XLSX.writeFile(wb, filename);
    console.log(`Excel ${filename} criado com suporte a Unidade LIVRES.`);
}

createLIVRESTemplate("MODELO_EQUIPA_LIVRES.xlsx");
