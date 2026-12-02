using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace RemarkableSync.document
{
    public enum RmPenColor
    {
        BLACK = 0,
        GREY = 1,
        WHITE = 2,
        YELLOW = 3,
        GREEN = 4,
        PINK = 5,
        BLUE = 6,
        RED = 7,
        GRAY_OVERLAP = 8,
        // All highlight colours share this value; the real colour is in RmLine.argb
        HIGHLIGHT = 9,
        GREEN_2 = 10,
        CYAN = 11,
        MAGENTA = 12,
        YELLOW_2 = 13
    }
}
