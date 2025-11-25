const { Client, LocalAuth,MessageMedia  } = require('whatsapp-web.js');
const { ChartJSNodeCanvas } = require('chartjs-node-canvas');
const fs = require('fs');
const qrcode = require('qrcode-terminal');
const TIMEOUT_DURATION = 150000; // 2,5 Menit (dalam milidetik)
const keluarAI = ["menu", "kembali", "exit", "stop", "selesai", "ulang"];
const userLastActivity = {}; // Simpan waktu terakhir user kirim pesan
const userLastQuestion = {};
const userPendingOptions = {};
const userPendingOptionsContext = {};
const timeoutMap = new Map(); // simpan timeout ID per user
const { OpenAI } = require('openai');
const { Parser } = require('json2csv');
const path = require('path');
const mime = require('mime-types'); // tambahkan
const stringSimilarity = require('string-similarity');
const Fuse = require('fuse.js');
const XLSX = require('xlsx');
const width = 800; // px
const height = 600; // px
const chartJSNodeCanvas = new ChartJSNodeCanvas({ width, height });


let data = [];

function sanitizeFilename(name) {
    return name
        .replace(/[\/\\?%*:|"<>]/g, '')   // hilangkan karakter ilegal
        .replace(/\s+/g, '_')             // ubah spasi jadi underscore
        .substring(0, 50);                // batasi panjang nama
}

try {
    const fileContent = fs.readFileSync('./data.json', 'utf-8');
    const parsedData = JSON.parse(fileContent);
    // Pastikan parsedData.data adalah array
    data = Array.isArray(parsedData.data) ? parsedData.data : [];
    dataString = JSON.stringify(data, null, 2); // pretty printed
} catch (err) {
    console.error("Gagal membaca atau parse file data.json:", err.message);
    data = [];
}

const semuaJudul = data.map(item => item["Rincian/Description"]);

// Konversi JSON ke CSV
function convertToCSV(json) {
    const parser = new Parser();
    return parser.parse(json);
}

async function generateCSVFile(data) {
    const fields = Object.keys(data);
    const parser = new Parser({ fields });
    const csv = parser.parse([data]);

    const fileName = `csv_${Date.now()}.csv`;
    const filePath = path.join(__dirname, fileName);
    fs.writeFileSync(filePath, csv, 'utf-8');
    return filePath;
}

async function generateChart(item) {
    const years = Object.keys(item).filter(k => !["Rincian/Description", "Satuan/Unit"].includes(k));
    const values = years.map(y => item[y]);

    const config = {
        type: 'line',
        data: {
            labels: years,
            datasets: [{
                label: `${item["Rincian/Description"]} (${item["Satuan/Unit"]})`,
                data: values,
                borderColor: 'blue',
                backgroundColor: 'rgba(54, 162, 235, 0.2)',
                fill: true,
                tension: 0.3
            }]
        },
        options: {
            responsive: false,
            plugins: {
                title: {
                    display: true,
                    text: item["Rincian/Description"]
                }
            }
        }
    };

    return await chartJSNodeCanvas.renderToBuffer(config);
}


async function generateExcelFile(data) {
    const fs = require('fs');
    const path = require('path');
    const XLSX = require('xlsx');

    const dataArray = Array.isArray(data) ? data.map(d => d.data) : [data.data];

    // Ambil semua key dari data pertama
    const allKeys = Object.keys(dataArray[0]);

    // Tentukan key tetap
    const fixedKeys = ['Rincian/Description', 'Satuan/Unit'];
    const dynamicKeys = allKeys
        .filter(k => !fixedKeys.includes(k))
        .sort(); // Sort alfabetis, bisa dibuat custom jika ingin urutan bulan

    const finalKeys = [...fixedKeys, ...dynamicKeys];

    // Susun ulang isi berdasarkan urutan kolom final
    const orderedDataArray = dataArray.map(row => {
        const ordered = {};
        for (const key of finalKeys) {
            ordered[key] = row[key] || '';
        }
        return ordered;
    });

    const worksheet = XLSX.utils.json_to_sheet(orderedDataArray, { header: finalKeys });
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Sheet1');

    // Tambahkan baris kosong
    const dataLength = orderedDataArray.length + 1; // +1 untuk header
    const emptyRow = `A${dataLength + 1}`;
    worksheet[emptyRow] = { t: 's', v: "" };

    // Tambahkan footer
    worksheet[`A${dataLength + 2}`] = { t: 's', v: "Sumber : BPS Kabupaten Nunukan" };
    const timestamp = new Date().toLocaleString('id-ID', { timeZone: 'Asia/Makassar' });
    worksheet[`A${dataLength + 3}`] = { t: 's', v: `Data diakses melalui VIRA pada ${timestamp}` };

    // Update range sheet
    const range = XLSX.utils.decode_range(worksheet['!ref']);
    range.e.r = dataLength + 2;
    worksheet['!ref'] = XLSX.utils.encode_range(range);

    // Ambil nama indikator dari data pertama
    const firstItem = Array.isArray(data) ? data[0] : data;
    const rawName = (firstItem?.data?.["Rincian/Description"] || firstItem?.label || "data").split('/')[0];
    const safeName = sanitizeFilename(rawName);

    const fileName = `${safeName}_${Date.now()}.xlsx`;
    const filePath = path.join(__dirname, fileName);

    XLSX.writeFile(workbook, filePath);

    return filePath;
}



function isFirstInteraction(sender) {
    return !(sender in userLastActivity);
}

function isTimeoutExceeded(sender) {
    const timeout = 2 * 60 * 1000; // 2 menit
    const last = userLastActivity[sender];
    return last && (Date.now() - last > timeout);
}

function updateUserActivity(sender) {
    userLastActivity[sender] = Date.now();
}

const userAIState = {}; // Simpan status pengguna
function setUserAIChatMode(user, active) {
    userAIState[user] = active;
}

function isUserInAIChatMode(user) {
    return userAIState[user] === true;
}

// function findMatchingIndicators(keyword) {
//     const descriptions = data.map(d => d["Rincian/Description"]);
//     console.log("Daftar deskripsi indikator:", descriptions);

//     const matches = stringSimilarity.findBestMatch(keyword, descriptions);

//     return matches.ratings
//         .filter(m => m.rating > 0.2)
//         .sort((a, b) => b.rating - a.rating)
//         .map(m => data.find(d => d["Rincian/Description"] === m.target));
// }

function findMatchingIndicators(keyword, maxResults = 5) {
    const descriptions = data.map(d => ({
        description: d["Rincian/Description"],
        item: d
    }));
    // console.log("Daftar deskripsi indikator:", descriptions);

    const fuse = new Fuse(descriptions, {
        keys: ['description'],
        threshold: 0.4, // Semakin rendah semakin ketat pencocokannya
        includeScore: true
    });

    const results = fuse.search(keyword);

    // Filter skor jika perlu, dan kembalikan item asli
    const options = results
        .filter(result => result.score <= 0.6)
        .slice(0, maxResults)
        .map(result => ({
            label: result.item.description,
            data: result.item.item
        }));

    return options;
}

const { GoogleGenerativeAI } = require("@google/generative-ai");
require('dotenv').config();

// Validasi API key
if (!process.env.GEMINI_API_KEY) {
    console.error('GEMINI_API_KEY tidak ditemukan di environment variables');
    process.exit(1);
}

if (!process.env.OPENAI_API_KEY) {
    console.error('OPENAI_API_KEY tidak ditemukan di environment variables');
    process.exit(1);
}

const openai = new OpenAI({
    apiKey: process.env.OPENAI_API_KEY,
    baseURL: 'https://ai.sumopod.com/v1'
});

const genAI = new GoogleGenerativeAI(process.env.GEMINI_API_KEY);

const baseKnowledge = `
- Jawab dengan ringkas dan tidak melebihi 375 kata
- Alamat dan Kontak BPS Badan Pusat Statistik Kabupaten Nunukan
Jl. Bharatu Muh. Aldy, Kompleks Perkantoran Vertikal, Nunukan Selatan
e-mail: bps6504@bps.go.id 
- Kepala BPS saat ini: Iskandar Ahmaddien
- 
- Akhiran setiap balasan selalu "Semoga informasi ini bermanfaat. Jika ada kebingungan, dapat live chat di website kami melalui https://nunukankab.bps.go.id/
atau datang langsung ke kantor Badan Pusat Statistik Kabupaten Nunukan di Jl. Bharatu Muh. Aldy, Kompleks Perkantoran Vertikal, Nunukan Selatan.

Untuk menampilkan grafik, ketik: chart [indikator yang diinginkan].
Untuk mengunduh file Excel, ketik: excel [indikator yang diinginkan]."
- Kalau ingin meminta file excel, dapat mengetikkan "excel [nama indikator]"
- Kalau ingin meminta grafik, dapat mengetikkan "chart [nama indikator]"
{
"instruction": "Gunakan data berikut untuk menjawab pertanyaan pengguna tentang statistik sosial-ekonomi. Berikan jawaban yang akurat, ringkas, dan dalam bahasa yang diminta (Indonesia atau Inggris). Jika diminta, buat ringkasan, tren, atau grafik sederhana berdasarkan data. Jika data tidak tersedia, tolong jangan mengarang data dan jelaskan bahwa informasi tidak ada.",
"Knowledge": {
    "region": "Kabupaten Nunukan",
    "source": "BPS Kabupaten Nunukan",
    ${dataString}
}
`;

const basePrompt = `
Kamu adalah VIRA, asisten virtual dari BPS Kabupaten Nunukan. Jawablah pertanyaan masyarakat dengan sopan, informatif, dan berdasarkan informasi berikut:

${baseKnowledge}

Pertanyaan:
`;

async function getViraReply(userInput) {
        const model = genAI.getGenerativeModel({ model: "gemini-1.5-flash" });
        const result = await model.generateContent(basePrompt + userInput);
        return result.response.text();
}

async function getViraReply_openai(userInput) {
    // Make a chat completion request
    const response = await openai.chat.completions.create({
    model: 'gpt-4.1-mini',
    messages: [
        { role: 'user', content: basePrompt + userInput }
    ],
    max_tokens: 500,
    temperature: 0.7
    });
    return response.choices[0].message.content;
}

function delay(ms) {
    return new Promise(resolve => setTimeout(resolve, ms));
}

async function getViraReplyWithRetry(lowerInput) {
    let aiReply = null;

    for (let attempt = 1; attempt <= 10; attempt++) {
        try {
            if (attempt % 2 !== 0) {
                // ganjil → coba OpenAI
                console.log(`Percobaan ${attempt}: pakai getViraReply_openai`);
                aiReply = await getViraReply_openai(lowerInput);
            } else {
                // genap → fallback ke yang biasa
                console.log(`Percobaan ${attempt}: pakai getViraReply`);
                aiReply = await getViraReply(lowerInput);
            }

            // kalau berhasil keluar dari loop
            return aiReply;
        } catch (err) {
            console.error(`Percobaan ${attempt} gagal:`, err.message || err);

            if (attempt < 10) {
                console.log("Tunggu 1 detik sebelum mencoba lagi...");
                await delay(1000);
                
            }
        }
    }
    console.error('Error calling OpenAI API:', error);
    return "Maaf, VIRA mengalami kendala teknis. Coba beberapa saat lagi ya.";
    throw new Error("Gagal mendapatkan aiReply setelah 10 kali percobaan.");
}

const client = new Client({
    authStrategy: new LocalAuth({ clientId: 'vira' }),
    puppeteer: {
        headless: true,
        args: ['--no-sandbox', '--disable-setuid-sandbox']
    }
});

// Objek untuk menyimpan pengirim unik
const uniqueSenders = new Set();
let currentDate = new Date().toLocaleDateString('id-ID');

function saveResultsToCSV() {
    try {
        const formattedDate = new Date().toISOString().slice(0, 10); // yyyy-mm-dd
        const row = `${formattedDate},${uniqueSenders.size}\n`;
        const filePath = 'chat_count.csv';

        // Jika file belum ada, buat header dulu
        if (!fs.existsSync(filePath)) {
            fs.writeFileSync(filePath, 'Tanggal,Jumlah_Pengirim_Unik\n', 'utf8');
        }

        fs.appendFileSync(filePath, row, 'utf8');
        console.log(`Data saved to CSV: ${formattedDate}, ${uniqueSenders.size} unique senders`);
    } catch (error) {
        console.error('Error saving to CSV:', error);
    }
}

client.on('qr', qr => {
    console.log('QR Code generated. Scan dengan WhatsApp Anda:');
    qrcode.generate(qr, { small: true });
});

client.on('ready', () => {
    console.log('WhatsApp Client is ready!');
    console.log('Bot VIRA sedang aktif dan siap melayani...');
});

client.on('message', async message => {
    // Skip jika pesan dari bot sendiri
    if (message.fromMe) return;
    
    // Hanya proses pesan teks
    if (message.type !== 'chat') return;

    const sender = message.from;
    
    try {
        // Tracking pengirim unik
        const today = new Date().toLocaleDateString('id-ID');
        if (today !== currentDate) {
            saveResultsToCSV();
            uniqueSenders.clear();
            currentDate = today;
            console.log('Hari berganti. Data disimpan dan counter direset.');
        }

        uniqueSenders.add(sender);
        console.log(`Pesan dari ${sender}. Total pengirim unik hari ini: ${uniqueSenders.size}`);

        // Proses pesan
        const isFirst = isFirstInteraction(sender);
        const isTimeout = isTimeoutExceeded(sender);
        updateUserActivity(sender);
        
        const text = message.body.trim().toUpperCase();
        
        const menuUtama = `Halo Sobat Perbatasan 👋

Aku *Vira*, siap membantu kamu 📊

Kamu butuh informasi tentang apa?

Silahkan *pilih menu layanan* dengan cara mengetik *kode layanan (tanpa titik)* ya:

A. VIRA AI Chat
B. Publikasi
C. Berita Resmi Statistik
D. Pembinaan Desa Cantik  
E. Pembinaan Statistik Sektoral  
F. Pojok Statistik  
G. Hubungi Kami  
H. Clash of Champion Chapter II
I. Rekrutmen Mitra

VIRA merupakan program unggulan BPS Kabupaten Nunukan
VIRA adalah Asisten Virtual Statistik Terpadu BPS Kabupaten Nunukan yang bisa memberimu informasi mengenai layanan-layanan di BPS Kabupaten Nunukan. 
Hubungi Vira melalui WhatsApp http://wa.me/6281357181360 \n\nProgram berbasis chatbot AI whatsapp yang diintegrasikan dengan ini diharapkan membantu bagi pengguna layanan untuk mendapatkan informasi dan pengetahuan terutama tentang penyelenggaraan statistik sektoral dan desa cantik secara mandiri
Cara menggunakannya sangat mudah, cukup pilih menu layanan yang tersedia dengan mengetik kode "A" untuk Publikasi dst layanan yang diinginkan.


_Data Mencerdaskan Bangsa 🇮🇩_

`;

        // Cek apakah user ingin keluar dari mode AI atau baru memulai
        if (isFirst || isTimeout || keluarAI.includes(text.toLowerCase())) {
            setUserAIChatMode(sender, false);
            await message.reply(menuUtama);
            return;
        }

        // Jika user sedang dalam mode AI chat
        if (isUserInAIChatMode(sender)) {
            const userQuestion = message.body.trim();
            // Reset timeout jika sudah ada
            if (timeoutMap.has(sender)) {
                clearTimeout(timeoutMap.get(sender));
            }
            // Set timeout baru
            if (timeoutMap.has(sender)) {
                clearTimeout(timeoutMap.get(sender));
            }
            const timeout = setTimeout(() => {
                if (isUserInAIChatMode(sender)) {
                    setUserAIChatMode(sender, false);
                    message.reply("Mode AI telah dihentikan otomatis. Ketik 'menu' untuk kembali ke menu utama.");
                }
                timeoutMap.delete(sender);
                delete userLastQuestion[sender];
            }, TIMEOUT_DURATION);
            timeoutMap.set(sender, timeout); 

            // Panggil Gemini API
            const lowerInput = userQuestion.toLowerCase();
            // Simpan pertanyaan terakhir user ke dalam memori (kecuali permintaan csv)
            // Jika user sedang memilih opsi dari hasil sebelumnya
            if (/^[1-5]$/.test(lowerInput) && userPendingOptions[sender]) {
                const selectedIndex = parseInt(lowerInput) - 1;
                const selectedData = userPendingOptions[sender][selectedIndex];
                
                if (!selectedData) {
                    await message.reply("Pilihan tidak valid. Silakan coba lagi.");
                    return;
                }
                if(userPendingOptionsContext[sender] == 'excel') {
                    const csvFilePath = await generateExcelFile(selectedData);
                    const fsPromises = require('fs').promises;

                    if (!fs.existsSync(csvFilePath)) {
                        await message.reply("Maaf, terjadi kesalahan saat membuat file.");
                        return;
                    }

                    const media = MessageMedia.fromFilePath(csvFilePath);
                    await client.sendMessage(sender, media, {
                        sendMediaAsDocument: true,
                        filename: path.basename(csvFilePath),
                        mimetype: 'text/csv'
                     // Hapus file
                    });
                    await fsPromises.unlink(csvFilePath);
                }
                if(userPendingOptionsContext[sender] == 'chart') {
                    try {
                        const chartBuffer = await generateChart(selectedData.data);
                        const media = new MessageMedia('image/png', chartBuffer.toString('base64'));
                        await client.sendMessage(message.from, media, { caption: `📊 Grafik ${selectedData.label}` });
                    } catch (err) {
                        console.error(err);
                        client.sendMessage(msg.from, "❌ Gagal membuat grafik");
                    }
                }
                delete userPendingOptions[sender]; // Reset pilihan
                delete userPendingOptionsContext[sender]; // Reset konteks
                return;
            }

            // Simpan pertanyaan terakhir (kecuali kalau cuma bilang "csv" dsb)
            if (!lowerInput.includes("csv") && !lowerInput.includes("excel") && !lowerInput.includes("xlsx")) {
                userLastQuestion[sender] = lowerInput;
            }

            if (lowerInput.includes("csv") || lowerInput.includes("excel") || lowerInput.includes("xlsx")) {
                let match = lowerInput.match(/\b(?:excel|csv|xlsx)\b\s*(.*)/);
                // let keyword = lowerInput.replace("csv", "").replace("excel", "").replace("xlsx", "").trim();
                let keyword = match ? match[1].trim() : lowerInput;


                if (!keyword && userLastQuestion[sender]) {
                    keyword = userLastQuestion[sender];
                }

                const matchingData = findMatchingIndicators(keyword); // Pencocokan fuzzy

                if (matchingData.length === 0) {
                    await message.reply("Tidak ditemukan indikator relevan untuk keyword tersebut. Silakan coba dengan kata kunci lain.\n contoh: 'excel TPT', 'grafik IPM', 'chart PDRB'");
                    return;
                } else if (matchingData.length === 1) {
                    // Kirim langsung jika hanya 1
                    const csvFilePath = await generateExcelFile(matchingData[0]);
                    const fsPromises = require('fs').promises;

                    if (!fs.existsSync(csvFilePath)) {
                        await message.reply("Maaf, terjadi kesalahan saat membuat file.");
                        return;
                    }

                    const media = MessageMedia.fromFilePath(csvFilePath);
                    await client.sendMessage(sender, media, {
                        sendMediaAsDocument: true,
                        filename: path.basename(csvFilePath),
                        mimetype: 'text/csv'
                    });

                    await fsPromises.unlink(csvFilePath);
                    return;
                } else {
                    // Kirim pilihan 5 teratas
                    const top5 = matchingData.slice(0, 5);
                    userPendingOptions[sender] = top5; // Simpan pilihan
                    userPendingOptionsContext[sender] = 'excel'; // Simpan konteks

                    const suggestionList = top5.map((d, i) => `${i + 1}. ${d.data["Rincian/Description"]}`).join("\n");
                    console.log("TOP 5 MATCHING DATA", top5);

                    await message.reply(`Saya menemukan beberapa indikator relevan:\n\n${suggestionList}\n\nBalas dengan angka 1–${top5.length} untuk memilih.`);

                    return;
                }
            }

            if (lowerInput.includes("chart") || lowerInput.includes("grafik")){
                // let keyword = lowerInput.replace("chart", "").replace("grafik", "").trim();
                let match = lowerInput.match(/\b(?:chart|grafik)\b\s*(.*)/);
                let keyword = match ? match[1].trim() : lowerInput;

                if (!keyword && userLastQuestion[sender]) {
                    keyword = userLastQuestion[sender];
                }
                const matchingData = findMatchingIndicators(keyword); // Pencocokan fuzzy

                if (matchingData.length === 0) {
                    await message.reply("Tidak ditemukan indikator relevan untuk keyword tersebut. Silakan coba dengan kata kunci lain.\n contoh: 'excel TPT', 'grafik IPM', 'chart PDRB'");
                    return;
                } else if (matchingData.length === 1) {
                    // Kirim langsung jika hanya 1

                    try {
                        const chartBuffer = await generateChart(matchingData[0].data);
                        const media = new MessageMedia('image/png', chartBuffer.toString('base64'));
                        await client.sendMessage(message.from, media, { caption: `📊 Grafik ${matchingData[0].label}` });
                    } catch (err) {
                        console.error(err);
                        client.sendMessage(msg.from, "❌ Gagal membuat grafik");
                    }
		    return;
                } else {
                    // Kirim pilihan 5 teratas
                    const top5 = matchingData.slice(0, 5);
                    userPendingOptions[sender] = top5; // Simpan pilihan
                    userPendingOptionsContext[sender] = 'chart';

                    const suggestionList = top5.map((d, i) => `${i + 1}. ${d.data["Rincian/Description"]}`).join("\n");
                    console.log("TOP 5 MATCHING DATA", top5);

                    await message.reply(`Saya menemukan beberapa indikator relevan:\n\n${suggestionList}\n\nBalas dengan angka 1–${top5.length} untuk memilih.`);

                    return;
                }
            }
            const aiReply = await getViraReplyWithRetry(lowerInput);
            await message.reply(aiReply);
            
            return;
        }

        // Menu utama
        switch (text) {
                case 'A':
                    setUserAIChatMode(sender, true);
                    await message.reply(`🧠 *Tanya VIRA AI* Aktif!
Kamu bisa menanyakan apa pun seputar Data statistik Kabupaten Nunukan

Kalau ingin kembali ke menu utama, ketik "menu", "kembali", atau "ulang".`);
                break;
            case 'B':
                await message.reply(`*Nunukan Dalam Angka* http://s.bps.go.id/nnkdalamangka\n*Kecamatan Dalam Angka* http://s.bps.go.id/kcda-nnk\n*Desa Dalam Angka* http://s.bps.go.id/dsda-nnk\n*PDRB Lapangan Usaha* http://s.bps.go.id/nnk-pdrb-lapangan-usaha\n*PDRB Pengeluaran* http://s.bps.go.id/nnk-pdrb-pengeluaran\n*Keadaan Angkatan Kerja* http://s.bps.go.id/nnk-kak\n*Indeks Pembangunan Manusia* http://s.bps.go.id/nnk-ipm\n*Indeks Kemahalan Konstruksi* http://s.bps.go.id/nnk-ikk\n*Statistik Gender* http://s.bps.go.id/nnk-statistik-gender\n*Statistik Potensi Desa* http://s.bps.go.id/nnk-statistik-podes\n*Analisis Survei Kebutuhan Data* http://s.bps.go.id/nnk-skd\n*Statistik Daerah* http://s.bps.go.id/nnk-statistik-daerah\n*Indikator Kesejahteraan Rakyat* http://s.bps.go.id/nnk-indikator-kesejahteraan\n*Direktori Hotel dan Akomodasi* http://s.bps.go.id/nnk-dhda\n*Statistik Hortikultura* http://s.bps.go.id/nnk-statistik-hortikultura\n*Profil Statistik Ibu & Anak* http://s.bps.go.id/nnk-statistik-ida\n\nUntuk kembali ke menu utama, ketik *menu*`);
                break;
            case 'C':
                await message.reply(`*Inflasi* http://s.bps.go.id/brsnnk-inflasi\n*Pertumbuhan Ekonomi* http://s.bps.go.id/brsnnk-pertumbuhanekonomi\n*Profil Kemiskinan* http://s.bps.go.id/brsnnk-kemiskinan\n*Pengangguran (TPT)* http://s.bps.go.id/brsnnk-pengangguran\n*Indeks Pembangunan Manusia (IPM)* http://s.bps.go.id/brsnnk-ipm\n*Statistik Pariwisata* http://s.bps.go.id/brsnnk-pariwisata\n*Statistik Hortikultura* http://s.bps.go.id/brsnnk-hortikultura\n*Indeks Ketimpangan Gender (IKG)* http://s.bps.go.id/brsnnk-ikg\n*Indeks Pemberdayaan Gender (IDG)* http://s.bps.go.id/brsnnk-idg\nUntuk kembali ke menu utama, ketik *menu*`);
                break;
            case 'D':
                await message.reply(`D1. Tentang Desa Cantik\nD2. Dasar Hukum\nD3. Kader Statistik\nD4. Desa Dalam Angka\nD5. Infografis\nD6. Leaflet\nD7. Materi Pelatihan\n\n  Untuk kembali ke menu utama, ketik "menu"`);
                break;
            case 'E':
                await message.reply(`E1. Dasar Hukum\nE2. Domain\nE3. Rekomendasi Statistik\nE4. Metadata \n\n Untuk kembali ke menu utama, ketik "menu"`);
                break;
            case 'F':
                await message.reply(`F1. Dasar Hukum\nF2. Program\nF3. Vitaminstik\nF4. Daftar Agen\n\n Untuk kembali ke menu utama, ketik "menu"`);
                break;
            case 'G':
                await message.reply(`*Untuk layanan informasi dan konsultasi statistik silahkan hubungi kami melalui:*\n\nWebsite Resmi BPS Kabupaten Nunukan* dapat diakses melalui \nhttps://nunukankab.bps.go.id\n\nCP Pelayanan Statistik Terpadu (PST): https://wa.me/6281357181360\n\nFacebook: https://www.facebook.com/bpsnunukan/ \n\nInstagram: https://www.instagram.com/bpskabnunukan/\n\nYouTube: https://www.youtube.com/@bpskabnunukan\n\n*Layanan Pengaduan*\n\n1. Google Form Pengaduan, http://s.bps.go.id/Pengaduan6504\n2. Website Layanan Aspirasi dan Pengaduan Online Rakyat, https://www.lapor.go.id/\n3. Website Sistem Layanan Pengaduan BPS, https://webapps.bps.go.id/pengaduan/wbs/beranda\n*Panduan dan Tutorial Vira*\n\nPanduan: http://s.bps.go.id/PanduanVira\nTutorial: http://s.bps.go.id/VideoVira\n\n Untuk kembali ke menu utama, ketik "menu"`);
                break;
            case 'H':
                await message.reply(`*Keperluan Clash of Champion Chapter II* dapat diakses melalui \nhttps://s.id/HSN6504-2024\n\n Link pendaftaran dapat diakses melalui\nhttp://s.bps.go.id/PendaftaranOlimpiadeMatematika-BPSNunukan2025`);
                break;
            case 'I':
                await message.reply(`*Rekrutmen Mitra*\n\n link pendaftaran/login dapat diakses melalui \nhttp://mitra.bps.go.id\n\n Gform pengaduan kalau ada kendala dapat diakses melalui \nhttp://s.bps.go.id/kendalarekrutmen2026-6504\n\n Untuk kembali ke menu utama, ketik "menu"`);
                break;

            // Submenu A1-A6
            case 'D1':
                await message.reply(`*Desa Cantik* merupakan sebuah program peningkatan kompetensi aparatur desa dalam pengelolaan dan pemanfaatan data sehingga perencanaan pembangunan desa menjadi lebih tepat sasaran.

Pemerintah Desa disebut sebagai Desa Cinta Statistik, jika:
a. memiliki Kader Statistik yang dilatih di BPS;
b. memiliki Output berupa Desa Dalam Angka dan Infografis; dan
c. hasil pada huruf b dipublikasikan pada Portal Satu Data Nunukan oleh walidata (Diskominfotik) selambat-lambatnya pada tahun berjalan.

Berikut link video sosialisasi Desa Cantik:
http://s.bps.go.id/SosialiasiDescanNunukan\n\nUntuk kembali ke menu Desa Cantik ketik "B" \n Untuk kembali ke menu utama, ketik "menu"`);
                break;
            case 'D2':
                await message.reply(`*Dasar Hukum Penyelenggaraan Desa Cinta Statistik* diantaranya sebagai berikut:

1. Undang-Undang Nomor 6 Tahun 2014 tentang Desa  
2. Peraturan Presiden Nomor 39 Tahun 2019 tentang Satu Data Indonesia  
3. SK Bupati tentang Tata Kelola Pembinaan Statistik Sektoral dan Desa Cantik

Dasar Hukum tersebut dapat diakses melalui link berikut:  
http://s.bps.go.id/DasarHukumDescanNunukan\n\nUntuk kembali ke menu Desa Cantik ketik "B" \n Untuk kembali ke menu utama, ketik "menu"`);
                break;
            case 'D3':
                await message.reply(`*Kader Statistik Desa/Kelurahan di Kabupaten Nunukan*

Kader Statistik memiliki tugas dan tanggung jawab untuk:  
a. mengolah data statistik yang ada di desa setiap tahunnya; dan  
b. pembuatan Desa Dalam Angka dan Infografis setiap tahunnya sesuai dengan tahapan proses bisnis statistik yang berlaku.

Berikut merupakan daftar kader statistik di Kabupaten Nunukan:  
http://s.id/NunukanDesa2025\n\nUntuk kembali ke menu Desa Cantik ketik "B" \n Untuk kembali ke menu utama, ketik "menu"`);
                break;
            case 'D4':
                await message.reply(`*Template Desa Dalam Angka*  
http://s.bps.go.id/TemplateDesaDalamAngka2025  

*Panduan Penyusunan Desa Dalam Angka*  
http://s.bps.go.id/PedomanDesaDalamAngka2025\n\nUntuk kembali ke menu Desa Cantik ketik "B" \n Untuk kembali ke menu utama, ketik "menu"`);
                break;
            case 'D5':
                await message.reply(`*Template Infografis*  
http://s.bps.go.id/TemplateInfografisDesaDalamAngka2025

*Tutorial Penyusunan Infografis*  
http://s.bps.go.id/TutorialInfografis\n\nUntuk kembali ke menu Desa Cantik ketik "B" \n Untuk kembali ke menu utama, ketik "menu"`);
                break;
            case 'D6':
                await message.reply(`*Template Leaflet*  
http://s.bps.go.id/TemplateLeafletDesaDalamAngka2024

*Prototype Leaflet*  
http://s.bps.go.id/ContohLeafletDesaDalamAngka2024

*Panduan Leaflet*  
http://s.bps.go.id/PedomanLeafletDesaDalamAngka2024\n\nUntuk kembali ke menu Desa Cantik ketik "B" \n Untuk kembali ke menu utama, ketik "menu"`);
                break;
            case 'D7':
                await message.reply(`*Materi Pelatihan*  
http://s.bps.go.id/MateriPelatihanDesaCantik

*Rekaman Pelatihan Desa Cantik 2025 Hari 1*
http://s.bps.go.id/RekamanPelatihanDesaCantikHari1

*Rekaman Pelatihan Desa Cantik 2025 Hari 2*
http://s.bps.go.id/RekamanPelatihanDesaCantikHari2\n\nUntuk kembali ke menu Desa Cantik ketik "B" \n Untuk kembali ke menu utama, ketik "menu"
                    `);
                break;    
            
            // Submenu C1-C4
            case 'E1':
                await message.reply(`*Dasar Hukum*  
Undang-Undang Nomor 16 Tahun 1997 tentang Statistik Pasal 13 :
"Badan BPS melakukan pembinaan terhadap penyelenggaraan statistik sektoral yang dilakukan oleh instansi pemerintah."

Peraturan Pemerintah Nomor 51 Tahun 1999 tentang Penyelenggaraan Statistik Pasal 14 dan 15:
"Mengatur pembinaan oleh BPS dalam hal metodologi, klasifikasi, dan pengintegrasian data statistik sektoral ke dalam sistem statistik nasional."

Peraturan Kepala BPS Nomor 7 Tahun 2008 tentang Pembinaan Penyelenggaraan Statistik Sektoral:
"Memberikan pedoman teknis bagi BPS dalam melakukan pembinaan statistik sektoral kepada instansi pemerintah."\n\nUntuk kembali ke menu PSS "C" \n Untuk kembali ke menu utama, ketik "menu"
                    `);
                break; 
            case 'E2':
                await message.reply(`*Domain 1 : Satu Data Indonesia*  
http://s.bps.go.id/paparan-domain1

*Domain 2 : Kualitas Data (Pemutakhiran)*
http://s.bps.go.id/paparan-domain2

*Domain 3 : Proses Bisnis Statistik*
http://s.bps.go.id/paparan-domain3

*Domain 4 : Kelembagaan*
http://s.bps.go.id/paparan-domain4

*Domain 5 : Sistem Statistik Nasional*
http://s.bps.go.id/paparan-domain5\n\nUntuk kembali ke menu PSS "C" \n Untuk kembali ke menu utama, ketik "menu"
                    `);
                break; 
            case 'E3':
                await message.reply(`*ROMANTIK (REKOMENDASI KEGIATAN STATISTIK)*  
Layanan bagi instansi pemerintah untuk mendapatkan rekomendasi penyelenggaraan kegiatan statistik sektoral dari BPS.
Untuk mengakses ROMANTIK, silakan kunjungi:
https://romantik.web.bps.go.id/\n\nUntuk kembali ke menu PSS "C" \n Untuk kembali ke menu utama, ketik "menu"
                    `);
                break; 
            case 'E4':
                await message.reply(`*METADA*
Metadata Statistik Sektoral adalah informasi yang menjelaskan tentang data statistik sektoral, termasuk definisi, metodologi, dan sumber data. BPS menyediakan layanan untuk mengakses metadata ini.
Untuk mengakses metadata statistik sektoral, silakan kunjungi: https://indah.bps.go.id/  \n\nUntuk kembali ke menu PSS "C" \n Untuk kembali ke menu utama, ketik "menu"
                    `);
                break; 

            // Submenu E1-E3
            case 'F1':
                await message.reply(`*Pojok Statistik* merupakan layanan kolaborasi antara Badan Pusat Statistik (BPS) dengan Perguruan Tinggi yang berfungsi sebagai media layanan dan promosi statistik di lingkungan universitas.

Tujuan dan Manfaat:
- Meningkatkan layanan dan promosi statistik di lingkungan universitas  
- Meningkatkan literasi dan kesadaran akan data statistik  
- Memperkuat Sistem Statistik Nasional (SSN)\n\nUntuk kembali ke menu Pojok Statistik ketik "E" \n Untuk kembali ke menu utama, ketik "menu"

*Dasar Hukum Penyelenggaraan Pojok Statistik*:

1. UU RI No. 16 Tahun 1997 tentang Statistik  
2. UU RI No. 14 Tahun 2008 tentang Keterbukaan Informasi Publik  
3. PP No. 51 Tahun 1999 tentang Penyelenggaraan Statistik  
4. PP No. 61 Tahun 2010 tentang Keterbukaan Informasi Publik  
5. Keputusan BPS No. 5 Tahun 2000 – Sistem Statistik Nasional  
6. Keputusan BPS No. 8 Tahun 2000 – Sinopsis Survei Statistik Khusus  
7. Peraturan BPS No. 7 Tahun 2020 – Organisasi dan Tata Kerja  
8. Peraturan BPS No. 1 Tahun 2009 – Uraian Tugas  
9. MoU Politeknik Negeri Nunukan – BPS Kabupaten Nunukan (No. 1845 / PL44/TU/2024 dan MOU-004/65040/2024)\n\nUntuk kembali ke menu Pojok Statistik ketik "E" \n Untuk kembali ke menu utama, ketik "menu"`);
                break;
            case 'F2':
                await message.reply(`*Program*
April
-Pembinaan Agen Statistik
-Edukasi Statistik: Vitaminstik Series 1
-KSM

Mei
-KSM (4 kali)
-Pembinaan Agen Statistik
-Edukasi Statistik: Vitaminstik Series 2
-Penyusunan Infografis

Juni
-KSM (2 kali)
-Pembinaan Agen Statistik
-Edukasi Statistik: Vitaminstik Series 3

Juli
-KSM (4 kali)
-Pembinaan Agen Statistik
-Edukasi Statistik: Vitaminstik Series 4

Agustus
-KSM (5 kali)
-Pembinaan Agen Statistik
-Edukasi Statistik: Vitaminstik Series 5
-Penyusunan Infografis

September
-KSM (2 kali)
-Pembinaan Agen Statistik
-Edukasi Statistik: Vitaminstik Series 6

Oktober
-KSM (5 kali)
-Pembinaan Agen Statistik
-Edukasi Statistik: Vitaminstik Series 7

November
-KSM (4 kali)
-Pembinaan Agen Statistik
-Edukasi Statistik: Vitaminstik Series 8
-Penyusunan Videografis

Desember
-KSM (4 kali)
-Pembinaan Agen Statistik
-Edukasi Statistik: Vitaminstik Series 9

Untuk jadwal lengkap dan informasi lebih lanjut, kunjungi: http://s.bps.go.id/pojoknnk-2025
\nUntuk kembali ke menu Pojok Statistik ketik "E" \n Untuk kembali ke menu utama, ketik "menu"`);
                break;
            case 'F3':
                await message.reply(`*Vitaminstik* adalah program edukasi statistik yang diselenggarakan oleh Pojok Statistik BPS Kabupaten Nunukan. Program ini bertujuan untuk meningkatkan literasi statistik masyarakat melalui berbagai materi edukatif.
Untuk mengakses materi Vitaminstik, kunjungi: http://s.bps.go.id/VitaminstikPojokStatistik\n\nUntuk kembali ke menu Pojok Statistik ketik "E" \n Untuk kembali ke menu utama, ketik "menu"`);
                break;
            case 'F4':
                await message.reply(`*Daftar Agen Statistik*
Anysia Lilo - https://wa.me/6282155096764
Ardiana Matius - https://wa.me/6285314947469
Dzikria Qonita - https://wa.me/6285245969565
Mujahida - https://wa.me/6285248554229
Nur Fatimah - https://wa.me/6282255045393
Ristha - https://wa.me/6282255193729
Siti Naisah - https://wa.me/6282311127157
                `);
                break
            default:
                // Pesan default jika tidak ada menu yang cocok
                await message.reply(`Maaf, Vira AI belum memahami pesan kamu 😔

Silakan pilih menu dengan mengetik huruf *A* sampai *G* saja.
Contoh: *A* untuk VIRA AI Chat

Ketik *MENU* untuk melihat daftar layanan.`);
                break;
        }

    } catch (error) {
        console.error('Error processing message:', error);
        await message.reply('Maaf, terjadi kesalahan sistem. Silakan coba lagi dalam beberapa saat.');
    }
});

// Error handlers
client.on('disconnected', (reason) => {
    console.log('Client was logged out:', reason);
});

client.on('auth_failure', (msg) => {
    console.error('Authentication failure:', msg);
});

// Initialize client
client.initialize();

// Handle shutdown untuk menyimpan data terakhir
process.on('SIGINT', () => {
    console.log('Saving data before shutdown...');
    saveResultsToCSV();
    client.destroy();
    process.exit(0);
});

process.on('SIGTERM', () => {
    console.log('Saving data before shutdown...');
    saveResultsToCSV();
    client.destroy();
    process.exit(0);
});